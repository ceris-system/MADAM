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
  sheets?: Array<{
    merges?: GridRange[];
    properties?: {
      sheetId?: number;
      title?: string;
      gridProperties?: { rowCount?: number; columnCount?: number };
    };
  }>;
};
type GridRange = {
  sheetId?: number;
  startRowIndex?: number;
  endRowIndex?: number;
  startColumnIndex?: number;
  endColumnIndex?: number;
};

type EditableChange = { field: string; value: string };
type MomRow = {
  dateWeek: string;
  concern: string;
  action: string;
  responsible: string;
  dateOfImplementation: string;
  statusRemarks: string;
};
type DropdownOptions = { areaAssignments: string[]; positions: string[] };
type DashboardDropdownOptions = {
  options: Record<string, string[]>;
  hiddenOptions: Record<string, string[]>;
};
type EmployeeTable = {
  values: unknown[][];
  headerRowIndex: number;
  headers: string[];
  empCodeColumnIndex: number;
};

const dashboardDateNumberFormat = "mmmm d, yyyy";
const attendanceMaxColumnIndex = 701;
const googleSheetsMaxColumnIndex = 18277;
const attendanceCrossTrainingFields = [
  { field: "astat", label: "A.STAT", offset: 0 },
  { field: "areaofcrosstrain", label: "AREA OF CROSS TRAIN", offset: 1 },
  { field: "remarks", label: "REMARKS", offset: 2 },
];
const attendanceRelieverFields = [
  { field: "astat", label: "A.STAT", offset: 0 },
  { field: "areaofreliever", label: "AREA OF RELIEVER", offset: 1 },
  { field: "nameofreliever", label: "NAME OF RELIEVER", offset: 2 },
];
const lookupSpreadsheetId = "1gV172bVQ99f5GObYjmPsi8sElzPssMdDv0R3Ztm9oNw";
const mikaUploadSpreadsheetId = "1Q8F0RZgX2so2Gu20MaX3BtMdavg81BviwdknKy6iU7I";
const areaAssignmentsBySpreadsheetName: Record<string, string[]> = {
  wipcompliance: ["WIP", "COMPLIANCE", "WIP - SEASONAL"],
  coordinatorsalesmarketing: ["COORDINATOR", "SALES"],
  crosstraineerelievergenworkerrelieverflo: [
    "CROSS TRAINEE - PM",
    "RELIEVER - GEN WORKER",
    "COMPLIANCE - RELIEVER",
    "FLO - BUFFER",
  ],
  flormpreweighingpmwashing: [
    "FLO",
    "RAW MAT",
    "PRE-WEIGHING",
    "PM",
    "WASHING AREA",
  ],
  fgfgsandovaltransport: ["FG", "FG-SANDOVAL", "TRANSPORT"],
};
const appendFields = new Set([
  "empcode",
  "status",
  "posting",
  "areaassignmentsection",
  "position",
]);
const masterlistNewEntryFieldAliases: Record<string, string[]> = {
  empcode: ["empcode"],
  fullname: ["fullname"],
  clientdeployment: ["clientdeployment"],
  plantwarehouselocation: ["plantwarehouselocation"],
  department: ["department"],
  area: ["area", "areaassignmentsection", "areaassignment", "section"],
  position: ["position"],
  dateofinternalorientation: ["dateofinternalorientation"],
  dateofpreemploymentorientation: ["dateofpreemploymentorientation"],
  datehired: ["datehired", "dateofhire", "hiringdate"],
  empstatus: ["empstatus", "employeestatus", "employmentstatus", "status"],
};
const masterlistNewEntryFields = new Set(
  Object.values(masterlistNewEntryFieldAliases).flat(),
);
const masterlistEditFields = new Set([
  "DEPARTMENT",
  "AREA",
  "AREA ASSIGNMENT/SECTION",
  "AREA ASSIGNMENT",
  "SECTION",
  "POSITION",
  "DATE OF INTERNAL ORIENTATION",
  "DATE OF PRE-EMPLOYMENT ORIENTATION",
  "DATE HIRED",
  "DATE OF HIRE",
  "HIRING DATE",
  "EMP STATUS",
  "EMPLOYEE STATUS",
  "EMPLOYMENT STATUS",
  "STATUS",
  "DATE OF INTERNAL REFRESHER (1ST) INCLUDE MMC TRAINING (OSH, BCR,GMP, BFS,WM,HM & ALLERGEN)",
  "DATE OF INTERNAL REFRESHER (2ND) INCLUDE MMC TRAINING",
  "DATE OF MMC REFRESHER (1ST)",
  "DATE OF MMC REFRESHER (2ND)",
  "MONTH OF HIRED",
  "D_REG",
  "CONTACT NUMBER",
  "D_BIRTH",
  "SEX",
  "CIVILSTAT",
  "COMPLETE ADDRESS",
  "MUNICIPALITY",
  "RATE",
].map(normalizeHeader));
const masterlistInactiveEditFields = new Set([
  "LAST DAY",
  "REASON",
  "REASON DETAILED",
  "DOCUMENT STATUS",
  "LACKING",
  "CLEARANCE SUBMITTED DATE",
  "WITH HOLD LAST SALARY AMOUNT",
  "CUT OFF HOLD",
].map(normalizeHeader));
const masterlistStatusFields = new Set([
  "EMP STATUS",
  "EMPLOYEE STATUS",
  "EMPLOYMENT STATUS",
  "STATUS",
].map(normalizeHeader));
const masterlistStatusOptions = new Set([
  "PROBATIONARY",
  "REGULAR",
  "CONTRACTUAL",
  "RELIEVER",
  "SEASONAL",
  "ON-CALL",
  "PROJECT-BASED",
  "CROSS TRAINEE",
  "MARKETING EVENT",
  "SALES",
]);
const leaveMonitoringHeaders = [
  "NO",
  "EMPCODE",
  "FULLNAME",
  "SECTION BLDG",
  "POSITION",
  "LEAVE TYPE",
  "RELIEVER BY",
  "IF OTHER LEAVE PLEASE SPECIFY",
  "DATE FILED",
  "LEAVE START",
  "LEAVE END",
  "NO OF DAYS",
  "APPROVE BY (INT)",
  "STATUS",
  "REMARKS",
];
const leaveMonitoringEditableFields = new Set(
  leaveMonitoringHeaders
    .filter((header) => !["NO", "NO OF DAYS"].includes(header))
    .map(normalizeHeader),
);
const leaveMonitoringStatusOptions = new Set([
  "APPROVED",
  "PENDING",
  "DISAPPROVED",
  "CANCELLED",
]);
const leaveMonitoringLeaveTypes = [
  "VACATION LEAVE (VL)",
  "SICK LEAVE (SL)",
  "PATERNITY LEAVE (PL)",
  "EMERGENCY LEAVE (EL)",
  "FUNERAL LEAVE (FL)",
  "MATERNITY LEAVE (ML)",
  "OTHER LEAVE (OL)",
];
const leaveMonitoringApprovers = [
  "MS. JANETTE",
  "MR. JANDEL",
  "MS. TERE",
  "MS. CECILLE",
];
const dashboardDropdownFields: Record<string, Set<string>> = {
  attendance: new Set(["shift", "attendancecategory"]),
  manning: new Set([
    "status",
    "posting",
    "areaassignmentsection",
    "position",
  ]),
  masterlist: new Set([
    "area",
    "areaassignmentsection",
    "areaassignment",
    "section",
    "position",
    "empstatus",
    "employeestatus",
    "employmentstatus",
    "status",
  ]),
  dashboard1: new Set(["statusremarks"]),
  dashboard2: new Set(["statusidr", "transfertoidr"]),
  dashboard3: new Set([
    "typeofleave",
    "withinformtocoordinator",
    "withleaveform",
    "transfertoidr",
  ]),
  dashboard5: new Set(["area", "position"]),
  leavemonitoring: new Set(["leavetype", "approvebyint"]),
};
const updateFields = new Set(["status", "lastday", "coorremarks"]);
const tardinessEditableFields = new Set([
  "timein",
  "lateperminute",
  "label",
  "occurrence",
  "statusidr",
  "transfertoidr",
]);
const tardinessEntryFields = new Set([
  "week",
  "date",
  "empcode",
  "fullname",
  "sectionbldg",
  "position",
  "timein",
  "lateperminute",
  "label",
  "occurrence",
  "statusidr",
  "transfertoidr",
]);
const idrEntryColumnAliases: Record<string, string[]> = {
  emploc: [
    "EMPLOC",
    "EMP LOC",
    "EMPLOYEE LOCATION",
    "EMPCODE",
    "EMP CODE",
    "EMPLOYEE CODE",
  ],
  fullname: ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
  area: [
    "AREA",
    "AREA ASSIGNMENT",
    "AREA ASSIGNMENT/SECTION",
    "SECTION",
    "SECTION-BLDG",
    "SECTION/BLDG",
  ],
  position: ["POSITION"],
  offensedate: ["OFFENSE/INCIDENT DATE", "OFFENSE DATE", "INCIDENT DATE"],
  month: ["MONTH"],
  noofinfractioncommitted: [
    "NO. OF INFRACTION COMMITTED",
    "NO OF INFRACTION COMMITTED",
    "NO. OF INFRACTIONS COMMITTED",
    "NUMBER OF INFRACTIONS COMMITTED",
  ],
  articleviolation: ["ARTICLE VIOLATION"],
  infractions: ["INFRACTIONS"],
  casedetail: ["CASE DETAIL"],
  casesubdetail: ["CASE SUB DETAIL", "CASE SUB-DETAIL", "CASE SUBDETAIL"],
  disciplinaryaction: ["DISCIPLINARY ACTION"],
  datenoticeexplainissued: [
    "DATE NOTICE TO EXPLAIN (NTE) ISSUED",
    "DATE NOTICE TO EXPLAIN NTE ISSUED",
    "DATE OF NOTICE TO EXPLAIN ISSUED",
    "DATE NTE ISSUED",
  ],
  dateofnoticedecision: [
    "DATE OF NOTICE OF DECISION",
    "DATE NOTICE OF DECISION",
  ],
  sectionheadapproveddateofsuspension: [
    "SECTION HEAD APPROVED DATE OF SUSPENSION",
    "SECTION HEAD APPROVED SUSPENSION DATE",
  ],
  status: ["STATUS"],
  remarks: ["REMARKS"],
};
const idrEntryFields = new Set(
  Object.keys(idrEntryColumnAliases),
);
const absentEntryFields = new Set([
  "week",
  "date",
  "empcode",
  "fullname",
  "sectionbldg",
  "position",
  "relievers",
  "specificreasonofabsent",
  "typeofleave",
  "withinformtocoordinator",
  "withleaveform",
  "occurrence",
  "remarks",
  "transfertoidr",
]);
const monitoringFieldValues: Record<string, Set<string>> = {
  statusidr: new Set(["", "TRANSFER"]),
  transfertoidr: new Set(["YES", "NO"]),
  typeofleave: new Set([
    "PERSONAL LEAVE/UNAUTHORIZED",
    "EMERGENCY LEAVE",
    "FUNERAL LEAVE",
    "N/A",
    "OTHER/SUSPENDED",
    "PATERNITY LEAVE",
    "PERSONAL LEAVE/AUTHORIZED",
    "SICK LEAVE",
    "VACANT",
    "PENDING/REPEAT APE",
    "RESIGNED",
    "RD 24/7",
  ]),
  withinformtocoordinator: new Set(["YES", "NO"]),
  withleaveform: new Set(["YES", "NO"]),
};
const tardinessColumnAliases: Record<string, string[]> = {
  empcode: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
  timein: ["TIME IN"],
  lateperminute: ["LATE PER MINUTE"],
  label: ["LABEL"],
  occurrence: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
  statusidr: ["STATUS / IDR", "STATUS IDR"],
  transfertoidr: ["TRANSFER TO IDR"],
  laterange: ["LATE RANGE"],
};
const tardinessEntryColumnAliases: Record<string, string[]> = {
  month: ["MONTH"],
  week: ["WEEK"],
  date: ["DATE"],
  empcode: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
  fullname: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
  sectionbldg: [
    "SECTION BLDG",
    "SECTION/BLDG",
    "AREA ASSIGNMENT/SECTION",
  ],
  position: ["POSITION"],
  timein: ["TIME IN"],
  lateperminute: ["LATE PER MINUTE"],
  label: ["LABEL"],
  occurrence: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
  statusidr: ["STATUS / IDR", "STATUS IDR"],
  transfertoidr: ["TRANSFER TO IDR"],
  laterange: ["LATE RANGE"],
};
const absentEntryColumnAliases: Record<string, string[]> = {
  month: ["MONTH"],
  week: ["WEEK"],
  date: ["DATE"],
  empcode: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
  fullname: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
  sectionbldg: [
    "SECTION BLDG",
    "SECTION/BLDG",
    "SECTION-BLDG",
    "AREA ASSIGNMENT/SECTION",
  ],
  position: ["POSITION"],
  relievers: ["RELIEVERS"],
  specificreasonofabsent: ["SPECIFIC REASON OF ABSENT"],
  typeofleave: ["TYPE OF LEAVE"],
  withinformtocoordinator: ["WITH INFORM TO COOR", "WITH INFORM TO COORDINATOR"],
  withleaveform: ["WITH LEAVE FORM", "WITH LEAVE FORM YES OR NO"],
  occurrence: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
  remarks: ["REMARKS"],
  transfertoidr: ["TRANSFER TO IDR", "TRANSFER TO IDR YES OR NO"],
};
const tardinessLateRanges: Record<string, string> = {
  "0": "1-10",
  "1": "11-20",
  "2": "21-30",
  "3": "31-40",
  "4": "41-50",
  "5": "51-60",
  "6": "60 ONWARDS",
};
const tardinessMonthNames = [
  "JANUARY",
  "FEBRUARY",
  "MARCH",
  "APRIL",
  "MAY",
  "JUNE",
  "JULY",
  "AUGUST",
  "SEPTEMBER",
  "OCTOBER",
  "NOVEMBER",
  "DECEMBER",
];
const attendanceCellCategories = new Set([
  "√",
  "AB",
  "LV",
  "SPD",
  "NON OPS",
  "UA",
  "SL",
  "EL",
  "NS",
  "RDOD",
]);
const momEditableHeaders = [
  "DATE/WEEK",
  "CONCERN",
  "ACTION",
  "RESPONSIBLE",
  "DATE OF IMPLEMENTATION",
  "STATUS REMARKS",
];
const momStatusOptions = ["PENDING", "ONGOING", "DONE"];
const momRowFields = [
  "dateWeek",
  "concern",
  "action",
  "responsible",
  "dateOfImplementation",
  "statusRemarks",
];

function sheetRange(sheetName: string, suffix: string): string {
  return `${
    encodeURIComponent(`'${sheetName.replace(/'/g, "''")}'!${suffix}`)
  }`;
}

function normalizeHeader(value: unknown): string {
  return String(value ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");
}

function validateManningSummary(
  value: unknown,
): Record<string, Record<string, string>> {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    throw new HttpError(400, "The shared Manning summary must be an object.");
  }
  const entries = Object.entries(value as Record<string, unknown>);
  if (entries.length > 100) {
    throw new HttpError(400, "The shared Manning summary has too many sections.");
  }
  const allowedFields = new Set(["1", "2", "3", "4", "6"]);
  const numberFields = new Set(["3", "4"]);
  const summary: Record<string, Record<string, string>> = {};
  for (const [section, rawFields] of entries) {
    if (
      !section || section.length > 120 || normalizeHeader(section) !== section ||
      !rawFields || typeof rawFields !== "object" || Array.isArray(rawFields)
    ) {
      throw new HttpError(
        400,
        "The shared Manning summary contains an invalid section.",
      );
    }
    const fields: Record<string, string> = {};
    for (const [field, rawValue] of Object.entries(
      rawFields as Record<string, unknown>,
    )) {
      if (
        !allowedFields.has(field) || typeof rawValue !== "string" ||
        rawValue.length > 200
      ) {
        throw new HttpError(
          400,
          "The shared Manning summary contains an invalid field.",
        );
      }
      const fieldValue = rawValue.trim();
      if (numberFields.has(field) && fieldValue) {
        const quantity = Number(fieldValue.replace(/,/g, ""));
        if (!Number.isFinite(quantity) || quantity < 0) {
          throw new HttpError(400, "Required quantities must be non-negative numbers.");
        }
      }
      if (numberFields.has(field)) {
        fields[field] = fieldValue
          ? String(Number(fieldValue.replace(/,/g, "")))
          : "";
      } else {
        fields[field] = fieldValue.toUpperCase();
      }
    }
    summary[section] = fields;
  }
  return summary;
}

async function getDashboardDropdownOptions(
  category: string,
  spreadsheetId: string,
): Promise<DashboardDropdownOptions> {
  const { data, error } = await adminClient
    .from("dashboard_dropdown_options")
    .select("field, option_value, is_deleted")
    .eq("category", category)
    .eq("spreadsheet_id", spreadsheetId)
    .order("option_value");
  if (error) {
    throw new HttpError(500, "Could not load shared dropdown options.");
  }
  const options: Record<string, string[]> = {};
  const hiddenOptions: Record<string, string[]> = {};
  for (const row of data || []) {
    const field = normalizeHeader(row.field);
    const target = row.is_deleted ? hiddenOptions : options;
    if (!target[field]) target[field] = [];
    target[field].push(String(row.option_value));
  }
  return { options, hiddenOptions };
}

function getActiveDropdownValues(
  field: string,
  defaults: string[],
  dropdownOptions: DashboardDropdownOptions,
): string[] {
  const hidden = new Set(
    (dropdownOptions.hiddenOptions[field] || []).map((value) =>
      value.trim().toUpperCase()
    ),
  );
  return [
    ...new Set([
      ...defaults,
      ...(dropdownOptions.options[field] || []),
    ].filter((value) => !hidden.has(value.trim().toUpperCase()))),
  ];
}

async function addDashboardDropdownOption(
  category: string,
  spreadsheetId: string,
  field: string,
  value: string,
): Promise<void> {
  const optionKey = value.trim().replace(/\s+/g, " ").toUpperCase();
  const { error } = await adminClient
    .from("dashboard_dropdown_options")
    .upsert({
      category,
      spreadsheet_id: spreadsheetId,
      field,
      option_key: optionKey,
      option_value: optionKey,
      is_deleted: false,
    }, {
      onConflict: "category,spreadsheet_id,field,option_key",
    });
  if (error) {
    throw new HttpError(500, "Could not save the shared dropdown option.");
  }
}

async function hideDashboardDropdownOption(
  category: string,
  spreadsheetId: string,
  field: string,
  value: string,
): Promise<void> {
  const optionKey = value.trim().replace(/\s+/g, " ").toUpperCase();
  const { error } = await adminClient
    .from("dashboard_dropdown_options")
    .upsert({
      category,
      spreadsheet_id: spreadsheetId,
      field,
      option_key: optionKey,
      option_value: optionKey,
      is_deleted: true,
    }, {
      onConflict: "category,spreadsheet_id,field,option_key",
    });
  if (error) {
    throw new HttpError(500, "Could not delete the shared dropdown option.");
  }
}

function normalizeEditableHeader(value: unknown): string {
  const header = normalizeHeader(value);
  return header === "postingnonposting" ? "posting" : header;
}

function findMomHeaderIndexes(row: unknown[]): number[] | null {
  const indexes = momEditableHeaders.map((expectedHeader) => {
    const matches = row.flatMap((header, index) =>
      normalizeHeader(header) === normalizeHeader(expectedHeader) ? [index] : []
    );
    return matches.length === 1 ? matches[0] : -1;
  });
  return indexes.every((index) => index >= 0) ? indexes : null;
}

function isMomHeaderRow(row: unknown[], headerIndexes: number[]): boolean {
  return momEditableHeaders.every((header, index) =>
    normalizeHeader(row[headerIndexes[index]]) === normalizeHeader(header)
  );
}

function isMomCurrentMeetingMarkerRow(
  row: unknown[],
  headerIndexes: number[],
): boolean {
  return isMomHeaderRow(row, headerIndexes) ||
    String(row[headerIndexes[0]] ?? "") === " " &&
      headerIndexes.slice(1).every((index) =>
        !String(row[index] ?? "").trim()
      );
}

function getMomDateKey(value: unknown): string {
  if (typeof value !== "string") return "";
  const text = value.trim();
  const monthNames = [
    "JANUARY",
    "FEBRUARY",
    "MARCH",
    "APRIL",
    "MAY",
    "JUNE",
    "JULY",
    "AUGUST",
    "SEPTEMBER",
    "OCTOBER",
    "NOVEMBER",
    "DECEMBER",
  ];
  const monthNumber = (name: string) =>
    monthNames.findIndex((monthName) =>
      monthName.startsWith(name.slice(0, 3).toUpperCase())
    ) + 1;
  const monthPattern =
    "January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Oct|Nov|Dec";
  let year = 0;
  let month = 0;
  let day = 0;
  let match = new RegExp(
    `\\b(${monthPattern})\\s+(\\d{1,2}),?\\s+(\\d{4})\\b`,
    "i",
  ).exec(text);
  if (match) {
    month = monthNumber(match[1]);
    day = Number(match[2]);
    year = Number(match[3]);
  } else {
    match = new RegExp(
      `\\b(\\d{1,2})\\s+(${monthPattern})\\s+(\\d{4})\\b`,
      "i",
    ).exec(text);
    if (match) {
      day = Number(match[1]);
      month = monthNumber(match[2]);
      year = Number(match[3]);
    } else {
      match = /\b(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})\b/.exec(text);
      if (match) {
        year = Number(match[1]);
        month = Number(match[2]);
        day = Number(match[3]);
      } else {
        match = /\b(\d{1,2})[/. -](\d{1,2})[/. -](\d{4})\b/.exec(text);
        if (!match) return "";
        month = Number(match[1]);
        day = Number(match[2]);
        year = Number(match[3]);
      }
    }
  }
  if (year < 1000 || year > 9999) return "";
  const timestamp = Date.UTC(year, month - 1, day);
  const date = new Date(timestamp);
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) return "";
  return date.toISOString().slice(0, 10);
}

function getMomTable(values: unknown[][]): {
  headerRowNumber: number;
  headerColumnIndexes: number[];
} {
  for (let index = 0; index < Math.min(values.length, 50); index++) {
    const indexes = findMomHeaderIndexes(values[index] || []);
    if (indexes) return { headerRowNumber: index + 1, headerColumnIndexes: indexes };
  }
  throw new HttpError(
    400,
    "The M.O.M sheet must contain DATE/WEEK, CONCERN, ACTION, RESPONSIBLE, DATE OF IMPLEMENTATION, and STATUS REMARKS headers.",
  );
}

function parseMomRows(
  value: unknown,
  customStatusOptions: string[] = [],
  hiddenStatusOptions: string[] = [],
): MomRow[] {
  if (!Array.isArray(value) || value.length < 1 || value.length > 100) {
    throw new HttpError(400, "Add between 1 and 100 M.O.M rows at a time.");
  }
  return value.map((entry) => {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
      throw new HttpError(400, "Each M.O.M row must contain the six editable fields.");
    }
    const row = entry as Record<string, unknown>;
    if (
      Object.keys(row).length !== momRowFields.length ||
      momRowFields.some((field) => !Object.prototype.hasOwnProperty.call(row, field))
    ) {
      throw new HttpError(400, "Each M.O.M row must contain only the six editable fields.");
    }
    const parsed: MomRow = {
      dateWeek: "",
      concern: "",
      action: "",
      responsible: "",
      dateOfImplementation: "",
      statusRemarks: "",
    };
    for (const field of momRowFields) {
      const fieldValue = row[field];
      if (typeof fieldValue !== "string" || fieldValue.length > 5000) {
        throw new HttpError(400, "M.O.M cell values must be text up to 5000 characters.");
      }
      if (field === "statusRemarks" && fieldValue) {
        const status = [
          ...momStatusOptions,
          ...customStatusOptions,
        ].find((option) =>
          option === fieldValue.toUpperCase() &&
          !hiddenStatusOptions.includes(option)
        );
        if (!status) {
          throw new HttpError(400, "Choose Pending, Ongoing, or Done for STATUS REMARKS.");
        }
        parsed.statusRemarks = status;
      } else {
        if (field === "dateWeek") parsed.dateWeek = fieldValue.toUpperCase();
        else if (field === "concern") parsed.concern = fieldValue.toUpperCase();
        else if (field === "action") parsed.action = fieldValue.toUpperCase();
        else if (field === "responsible") parsed.responsible = fieldValue.toUpperCase();
        else if (field === "dateOfImplementation") {
          if (fieldValue) {
            googleDateSerial(
              fieldValue,
              "Enter a valid DATE OF IMPLEMENTATION.",
            );
          }
          parsed.dateOfImplementation = fieldValue.toUpperCase();
        }
      }
    }
    if (!momRowFields.some((field) => String(row[field]).trim())) {
      throw new HttpError(400, "Each M.O.M row must contain at least one value.");
    }
    return parsed;
  });
}

function requireEmployeeCode(value: unknown): string {
  if (typeof value !== "string") {
    throw new HttpError(400, "Enter an employee code.");
  }
  const empCode = value.trim().toUpperCase();
  if (!empCode || empCode.length > 100) {
    throw new HttpError(400, "Employee code is required and must be at most 100 characters.");
  }
  return empCode;
}

function parseChanges(
  value: unknown,
  allowedFields: Set<string>,
  customOptions: Record<string, string[]> = {},
  hiddenOptions: Record<string, string[]> = {},
): EditableChange[] {
  if (!Array.isArray(value) || value.length > allowedFields.size) {
    throw new HttpError(400, "Choose valid editable fields.");
  }
  const seenFields = new Set<string>();
  return value.map((entry) => {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
      throw new HttpError(400, "Each change must contain a field and text value.");
    }
    const change = entry as { field?: unknown; value?: unknown };
    const field = normalizeHeader(change.field);
    if (!allowedFields.has(field) || seenFields.has(field)) {
      throw new HttpError(400, "Choose each editable field only once.");
    }
    if (typeof change.value !== "string" || change.value.length > 5000) {
      throw new HttpError(400, "Field values must be text up to 5000 characters.");
    }
    const normalizedValue = change.value.toUpperCase();
    const allowedValues = monitoringFieldValues[field];
    const hiddenValues = hiddenOptions[field] || [];
    if (
      allowedValues && !allowedValues.has(normalizedValue) &&
      !customOptions[field]?.includes(normalizedValue)
    ) {
      throw new HttpError(
        400,
        field === "statusidr"
          ? "Choose Transfer or leave Status / IDR empty."
          : field === "transfertoidr"
          ? "Choose Yes or No for Transfer to IDR."
          : field === "withinformtocoordinator"
          ? "Choose Yes or No for With Inform to Coor."
          : field === "withleaveform"
          ? "Choose Yes or No for With Leave Form."
          : "Choose a valid Type of Leave option.",
      );
    }
    if (hiddenValues.includes(normalizedValue)) {
      throw new HttpError(400, "Choose an option that is still available.");
    }
    seenFields.add(field);
    return {
      field,
      value: ["leavetype", "approvebyint"].includes(field)
        ? change.value.trim()
        : normalizedValue,
    };
  });
}

function findTardinessHeader(
  values: unknown[][],
  columnAliases: Record<string, string[]> = tardinessColumnAliases,
): {
  headerRowNumber: number;
  columnIndexes: Record<string, number>;
} {
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const columnIndexes: Record<string, number> = {};
    let hasAllColumns = true;
    for (const [field, aliases] of Object.entries(columnAliases)) {
      const normalizedAliases = new Set(aliases.map(normalizeHeader));
      const matches = row.flatMap((header, index) =>
        normalizedAliases.has(normalizeHeader(header)) ? [index] : []
      );
      if (matches.length !== 1) {
        hasAllColumns = false;
        break;
      }
      columnIndexes[field] = matches[0];
    }
    if (hasAllColumns) {
      return { headerRowNumber: rowIndex + 1, columnIndexes };
    }
  }
  throw new HttpError(
    400,
    `The monitoring sheet needs unique ${
      Object.values(columnAliases).map((aliases) => aliases[0]).join(", ")
    } columns.`,
  );
}

function findIdrHeader(values: unknown[][]): {
  headerRowNumber: number;
  columnIndexes: Record<string, number>;
} {
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const columnIndexes: Record<string, number> = {};
    let hasAllColumns = true;
    for (const [field, aliases] of Object.entries(idrEntryColumnAliases)) {
      const normalizedAliases = new Set(aliases.map(normalizeHeader));
      const matches = row.flatMap((header, index) =>
        index >= 1 &&
            index < 18 &&
            normalizedAliases.has(normalizeHeader(header))
          ? [index]
          : []
      );
      if (matches.length !== 1) {
        hasAllColumns = false;
        break;
      }
      columnIndexes[field] = matches[0];
    }
    if (hasAllColumns) {
      return { headerRowNumber: rowIndex + 1, columnIndexes };
    }
  }
  throw new HttpError(
    400,
    "The IDR sheet must have one unique column for each new-entry field.",
  );
}

function findEmployeeInLookupSheet(
  values: unknown[][],
  empCode: string,
  sheetLabel: string,
): {
  found: boolean;
  employee: { fullname: string; sectionbldg: string; position: string };
  missingFields: string[];
} {
  const columnAliases = {
    empcode: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
    fullname: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
    sectionbldg: ["SECTION BLDG", "SECTION/BLDG"],
    position: ["POSITION"],
  };
  const headerCandidates: Array<{
    rowIndex: number;
    columns: Record<string, number>;
  }> = [];
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const columns: Record<string, number> = {};
    let hasRequiredColumns = true;
    for (const field of ["empcode", "fullname"] as const) {
      const aliases = columnAliases[field];
      const normalizedAliases = new Set(aliases.map(normalizeHeader));
      const matches = row.flatMap((header, index) =>
        normalizedAliases.has(normalizeHeader(header)) ? [index] : []
      );
      if (matches.length !== 1) {
        hasRequiredColumns = false;
        break;
      }
      columns[field] = matches[0];
    }
    if (!hasRequiredColumns) continue;
    for (const field of ["sectionbldg", "position"] as const) {
      const aliases = columnAliases[field];
      const normalizedAliases = new Set(aliases.map(normalizeHeader));
      const matches = row.flatMap((header, index) =>
        normalizedAliases.has(normalizeHeader(header)) ? [index] : []
      );
      if (matches.length === 1) columns[field] = matches[0];
    }
    headerCandidates.push({ rowIndex, columns });
  }
  if (headerCandidates.length !== 1) {
    throw new HttpError(
      400,
      `Could not uniquely locate EMPCODE and FULLNAME headers in the ${sheetLabel} sheet.`,
    );
  }

  const { rowIndex: headerRowIndex, columns } = headerCandidates[0];
  const matches = values.slice(headerRowIndex + 1).filter((row) =>
    String(row?.[columns.empcode] ?? "").trim().toUpperCase() === empCode
  );
  if (!matches.length) {
    return {
      found: false,
      employee: { fullname: "", sectionbldg: "", position: "" },
      missingFields: [],
    };
  }
  if (matches.length > 1) {
    throw new HttpError(
      409,
      `Employee code "${empCode}" appears more than once in the ${sheetLabel} sheet.`,
    );
  }
  const [employee] = matches;
  const sectionbldg = columns.sectionbldg === undefined
    ? ""
    : String(employee[columns.sectionbldg] ?? "").trim();
  const position = columns.position === undefined
    ? ""
    : String(employee[columns.position] ?? "").trim();
  const missingFields = [];
  if (!sectionbldg) missingFields.push("SECTION BLDG");
  if (!position) missingFields.push("POSITION");
  return {
    found: true,
    employee: {
      fullname: String(employee[columns.fullname] ?? "").trim(),
      sectionbldg,
      position,
    },
    missingFields,
  };
}

function parsePlantillaRowChanges(
  value: unknown,
  allowedFields: Set<string>,
): Array<{ field: string; value: string }> {
  if (!Array.isArray(value) || value.length > 10) {
    throw new HttpError(400, "Choose valid employee fields.");
  }
  const changes: Array<{ field: string; value: string }> = [];
  const seenFields = new Set<string>();
  for (const entry of value) {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
      throw new HttpError(400, "Each change must contain a field and text value.");
    }
    const change = entry as { field?: unknown; value?: unknown };
    const field = normalizeHeader(change.field);
    const canonicalField = ["area", "areaassignment", "section"]
      .includes(field)
      ? "areaassignmentsection"
      : field === "postingnonposting"
      ? "posting"
      : field;
    if (
      !allowedFields.has(canonicalField) ||
      seenFields.has(canonicalField) ||
      typeof change.value !== "string" ||
      change.value.length > 5000
    ) {
      throw new HttpError(400, "Choose valid employee fields.");
    }
    seenFields.add(canonicalField);
    changes.push({ field: canonicalField, value: change.value.trim() });
  }
  return changes;
}

function plantillaColumnIndex(
  table: EmployeeTable,
  aliases: string[],
  label: string,
  sheetLabel = "ATTENDANCE CROSS TRAINING",
): number {
  const normalizedAliases = new Set(aliases.map(normalizeHeader));
  const matches = table.headers.flatMap((header, index) =>
    normalizedAliases.has(normalizeHeader(header)) ? [index] : []
  );
  if (matches.length !== 1) {
    throw new HttpError(
      400,
      `The ${sheetLabel} tab must contain exactly one ${label} column.`,
    );
  }
  return matches[0];
}

function optionalPlantillaColumnIndex(
  table: EmployeeTable,
  aliases: string[],
  label: string,
  sheetLabel: string,
): number {
  const normalizedAliases = new Set(aliases.map(normalizeHeader));
  const matches = table.headers.flatMap((header, index) =>
    normalizedAliases.has(normalizeHeader(header)) ? [index] : []
  );
  if (matches.length > 1) {
    throw new HttpError(
      400,
      `The ${sheetLabel} tab must contain at most one ${label} column.`,
    );
  }
  return matches[0] ?? -1;
}

function findMikaEmployee(
  values: unknown[][],
  empCode: string,
): {
  found: boolean;
  employee: { fullname: string; sectionbldg: string; position: string };
  missingFields: string[];
} {
  const matches = values.filter((row) =>
    String(row?.[0] ?? "").trim().toUpperCase() === empCode
  );
  if (!matches.length) {
    return {
      found: false,
      employee: { fullname: "", sectionbldg: "", position: "" },
      missingFields: [],
    };
  }
  if (matches.length > 1) {
    throw new HttpError(
      409,
      `Employee code "${empCode}" appears more than once in the MIKA sheet.`,
    );
  }
  const fullname = String(matches[0]?.[1] ?? "").trim();
  return {
    found: true,
    employee: { fullname, sectionbldg: "", position: "" },
    missingFields: fullname ? [] : ["FULLNAME"],
  };
}

function validateMikaUploadRows(value: unknown): string[][] {
  if (!Array.isArray(value) || value.length === 0) {
    throw new HttpError(400, "Upload at least one employee row.");
  }
  if (value.length > 5000) {
    throw new HttpError(400, "Upload no more than 5,000 employee rows at a time.");
  }

  const rows: string[][] = [];
  const seenEmployeeCodes = new Set<string>();
  let totalCharacters = 0;
  for (const [index, rawRow] of value.entries()) {
    if (!Array.isArray(rawRow) || rawRow.length !== 6) {
      throw new HttpError(
        400,
        `Row ${index + 1} must contain exactly six columns.`,
      );
    }
    const row: string[] = [];
    for (const rawCell of rawRow) {
      if (typeof rawCell !== "string") {
        throw new HttpError(400, `Row ${index + 1} contains invalid data.`);
      }
      const cell = rawCell.trim();
      if (cell.length > 1000) {
        throw new HttpError(
          400,
          `Row ${index + 1} contains a cell longer than 1,000 characters.`,
        );
      }
      totalCharacters += cell.length;
      if (totalCharacters > 2_000_000) {
        throw new HttpError(400, "The upload data is too large.");
      }
      row.push(cell);
    }
    if (!row[0]) {
      throw new HttpError(400, `Row ${index + 1} is missing the Employee No.`);
    }
    if (!row[1]) {
      throw new HttpError(400, `Row ${index + 1} is missing the Full Name.`);
    }
    const employeeCode = row[0].toUpperCase();
    if (seenEmployeeCodes.has(employeeCode)) {
      throw new HttpError(
        400,
        `Employee No. "${row[0]}" appears more than once.`,
      );
    }
    seenEmployeeCodes.add(employeeCode);
    rows.push(row);
  }
  return rows;
}

function getTardinessLateRange(label: string): string {
  const match = /(?:^|\D)([0-6])(?=\D|$)/.exec(label);
  return match ? tardinessLateRanges[match[1]] : "";
}

function googleDateSerial(
  value: string,
  errorMessage = "Enter a valid last-day date.",
): number {
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) throw new HttpError(400, errorMessage);
  const [, yearText, monthText, dayText] = match;
  const year = Number(yearText);
  const month = Number(monthText);
  const day = Number(dayText);
  const timestamp = Date.UTC(year, month - 1, day);
  const date = new Date(timestamp);
  if (
    date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    throw new HttpError(400, errorMessage);
  }
  return (timestamp - Date.UTC(1899, 11, 30)) / 86_400_000;
}

function validateChanges(
  changes: EditableChange[],
  options: DropdownOptions,
  customOptions: Record<string, string[]> = {},
  hiddenOptions: Record<string, string[]> = {},
): EditableChange[] {
  return changes.map(({ field, value }) => {
    if (field === "empcode") {
      return { field, value: requireEmployeeCode(value) };
    }
    if (field === "status") {
      const normalized = value.trim().toUpperCase();
      if (
        normalized &&
        !getActiveDropdownValues(
          "status",
          ["ACTIVE", "INACTIVE", "AWOL"],
          { options: customOptions, hiddenOptions },
        ).includes(normalized)
      ) {
        throw new HttpError(400, "Choose Active, Inactive, or AWOL for status.");
      }
      return { field, value: normalized };
    }
    if (field === "posting") {
      const normalized = value.trim().toUpperCase();
      if (
        normalized &&
        !getActiveDropdownValues(
          "posting",
          ["POSTING", "NON-POSTING"],
          { options: customOptions, hiddenOptions },
        ).includes(normalized)
      ) {
        throw new HttpError(400, "Choose Posting or Non-Posting.");
      }
      return { field, value: normalized };
    }
    if (field === "lastday" && value) googleDateSerial(value);
    if (
      field === "areaassignmentsection" && value &&
      !getActiveDropdownValues(
        "areaassignmentsection",
        options.areaAssignments,
        { options: customOptions, hiddenOptions },
      ).some((option) =>
        option.trim().toUpperCase() === value.trim().toUpperCase()
      )
    ) {
      throw new HttpError(400, "Choose an area assignment from the available list.");
    }
    if (
      field === "position" && value &&
      !getActiveDropdownValues(
        "position",
        options.positions,
        { options: customOptions, hiddenOptions },
      ).some((option) =>
        option.trim().toUpperCase() === value.trim().toUpperCase()
      )
    ) {
      throw new HttpError(400, "Choose a position from the available list.");
    }
    return { field, value: value.toUpperCase() };
  });
}

function userEnteredValue(change: EditableChange) {
  if (change.field === "lastday" && change.value) {
    return { numberValue: googleDateSerial(change.value) };
  }
  return { stringValue: change.value };
}

function googleCellData(change: EditableChange): Record<string, unknown> {
  const cell: Record<string, unknown> = {
    userEnteredValue: userEnteredValue(change),
  };
  if (change.field === "lastday" && change.value) {
    cell.userEnteredFormat = {
      numberFormat: { type: "DATE", pattern: dashboardDateNumberFormat },
    };
  }
  return cell;
}

function googleCellFields(change: EditableChange): string {
  return change.field === "lastday" && change.value
    ? "userEnteredValue,userEnteredFormat.numberFormat"
    : "userEnteredValue";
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

function countMasterlistStatusValues(values: unknown): {
  active: number;
  inactive: number;
} {
  const rows = Array.isArray(values) ? values : [];
  return rows.reduce((counts, row) => {
    const status = String(Array.isArray(row) ? row[0] ?? "" : row ?? "")
      .trim()
      .toUpperCase();
    if (status === "ACTIVE") counts.active += 1;
    else if (status === "SEPARATED") counts.inactive += 1;
    return counts;
  }, { active: 0, inactive: 0 });
}

async function getEmployeeTable(
  spreadsheetId: string,
  sheetName: string,
  rangeSuffix = "A1:Z",
): Promise<EmployeeTable> {
  const range = sheetRange(sheetName, rangeSuffix);
  const result = await googleApi(
    `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${range}`,
  );
  const values: unknown[][] = Array.isArray(result.values)
    ? result.values
    : [];
  const candidates: Array<{ rowIndex: number; columnIndex: number }> = [];
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const empCodeColumns = row
      .map((cell, index) => normalizeHeader(cell) === "empcode" ? index : -1)
      .filter((index) => index >= 0);
    const distinctHeaders = new Set(row.map(normalizeHeader).filter(Boolean));
    if (empCodeColumns.length === 1 && distinctHeaders.size >= 2) {
      candidates.push({ rowIndex, columnIndex: empCodeColumns[0] });
    }
  }
  if (candidates.length !== 1) {
    throw new HttpError(
      400,
      "Could not uniquely locate the EMPCODE header in the first 50 rows.",
    );
  }
  const { rowIndex: headerRowIndex, columnIndex: empCodeColumnIndex } =
    candidates[0];
  const headers = (values[headerRowIndex] || []).map((cell) =>
    String(cell ?? "").trim()
  );
  while (headers.length && !headers[headers.length - 1]) headers.pop();
  return { values, headerRowIndex, headers, empCodeColumnIndex };
}

function getMasterlistHeaderIndexes(headers: string[]): Map<string, number> {
  const indexes = new Map<string, number>();
  headers.forEach((header, index) => {
    const field = normalizeHeader(header);
    if (!field) return;
    if (indexes.has(field)) {
      throw new HttpError(
        400,
        `The MASTERLIST TEMPLATE sheet has duplicate "${header}" headers.`,
      );
    }
    indexes.set(field, index);
  });
  for (const field of ["no", "empcode", "fullname"]) {
    if (!indexes.has(field)) {
      throw new HttpError(
        400,
        `The MASTERLIST TEMPLATE sheet must contain a ${field.toUpperCase()} column.`,
      );
    }
  }
  return indexes;
}

function getLeaveMonitoringColumnIndexes(table: EmployeeTable): Map<string, number> {
  const indexes = new Map<string, number>();
  for (const header of leaveMonitoringHeaders) {
    const field = normalizeHeader(header);
    const matches = table.headers
      .map((candidate, index) =>
        normalizeHeader(candidate) === field ? index : -1
      )
      .filter((index) => index >= 0);
    if (matches.length !== 1) {
      throw new HttpError(
        400,
        `The LEAVE MONITORING tab must contain exactly one "${header}" column.`,
      );
    }
    indexes.set(field, matches[0]);
  }
  return indexes;
}

async function findLeaveMonitoringEmployee(empCode: string): Promise<{
  found: boolean;
  employee: { fullname: string; sectionbldg: string; position: string };
}> {
  const table = await getEmployeeTable(
    mikaUploadSpreadsheetId,
    "MASTERLIST TEMPLATE",
    "A1:AQ10000",
  );
  const indexes = getMasterlistHeaderIndexes(table.headers);
  const findColumn = (aliases: string[], label: string): number => {
    for (const alias of aliases) {
      const normalizedAlias = normalizeHeader(alias);
      const matches = table.headers
        .map((header, index) =>
          normalizeHeader(header) === normalizedAlias ? index : -1
        )
        .filter((index) => index >= 0);
      if (matches.length > 1) {
        throw new HttpError(
          400,
          `The MASTERLIST TEMPLATE sheet has duplicate ${label} columns.`,
        );
      }
      if (matches.length === 1) return matches[0];
    }
    throw new HttpError(
      400,
      `The MASTERLIST TEMPLATE sheet must contain a ${label} column.`,
    );
  };
  const sectionIndex = findColumn(
    [
      "SECTION BLDG",
      "SECTION/BLDG",
      "AREA ASSIGNMENT/SECTION",
      "AREA ASSIGNMENT",
      "AREA",
      "SECTION",
    ],
    "SECTION BLDG",
  );
  const positionIndex = findColumn(["POSITION"], "POSITION");
  const fullnameIndex = indexes.get("fullname");
  if (fullnameIndex === undefined) {
    throw new HttpError(400, "The MASTERLIST TEMPLATE sheet needs a FULLNAME column.");
  }
  const matches = matchingEmployeeRows(table, empCode);
  if (!matches.length) {
    return {
      found: false,
      employee: { fullname: "", sectionbldg: "", position: "" },
    };
  }
  if (matches.length > 1) {
    throw new HttpError(
      409,
      `Employee code "${empCode}" appears more than once in MASTERLIST TEMPLATE.`,
    );
  }
  const row = table.values[matches[0]] || [];
  const employee = {
    fullname: String(row[fullnameIndex] ?? "").trim(),
    sectionbldg: String(row[sectionIndex] ?? "").trim(),
    position: String(row[positionIndex] ?? "").trim(),
  };
  if (!employee.fullname || !employee.sectionbldg || !employee.position) {
    throw new HttpError(
      400,
      `The MASTERLIST TEMPLATE row for "${empCode}" is missing FULLNAME, SECTION BLDG, or POSITION.`,
    );
  }
  return { found: true, employee };
}

function masterlistDateSerial(value: string): number {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (!match) throw new HttpError(400, "Enter a valid date.");
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(Date.UTC(year, month - 1, day));
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    throw new HttpError(400, "Enter a valid date.");
  }
  return (date.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000;
}

function masterlistSixMonthCutoffSerial(today: string): number {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(today);
  if (!match) throw new HttpError(400, "Enter a valid current date.");
  masterlistDateSerial(today);
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const cutoffMonth = new Date(Date.UTC(year, month - 1 - 6, 1));
  const cutoffYear = cutoffMonth.getUTCFullYear();
  const cutoffMonthIndex = cutoffMonth.getUTCMonth();
  const cutoffDay = Math.min(
    day,
    new Date(Date.UTC(cutoffYear, cutoffMonthIndex + 1, 0)).getUTCDate(),
  );
  return (Date.UTC(cutoffYear, cutoffMonthIndex, cutoffDay) -
    Date.UTC(1899, 11, 30)) / 86_400_000;
}

function isMasterlistDateField(field: string): boolean {
  return field.includes("date") ||
    ["birthday", "birthdate", "dob", "dbirth", "dreg", "lastday"].includes(field);
}

function headerColumnIndex(table: EmployeeTable, field: string): number {
  const matches = table.headers
    .map((header, index) =>
      normalizeEditableHeader(header) === field ? index : -1
    )
    .filter((index) => index >= 0);
  if (matches.length !== 1) {
    throw new HttpError(
      400,
      `The MANNING tab must contain exactly one ${field.toUpperCase()} column.`,
    );
  }
  return matches[0];
}

function matchingEmployeeRows(
  table: EmployeeTable,
  empCode: string,
): number[] {
  const normalizedCode = empCode.trim().toUpperCase();
  const matches: number[] = [];
  for (
    let rowIndex = table.headerRowIndex + 1;
    rowIndex < table.values.length;
    rowIndex++
  ) {
    const value = String(
      (table.values[rowIndex] || [])[table.empCodeColumnIndex] ?? "",
    ).trim();
    if (value && value.toUpperCase() === normalizedCode) {
      matches.push(rowIndex);
    }
  }
  return matches;
}

function uniqueEmployeeRow(table: EmployeeTable, empCode: string): number {
  const matches = matchingEmployeeRows(table, empCode);
  if (!matches.length) {
    throw new HttpError(404, "No row was found for that EMPCODE.");
  }
  if (matches.length !== 1) {
    throw new HttpError(
      409,
      "That EMPCODE appears more than once. Correct the duplicate codes before editing this employee.",
    );
  }
  return matches[0];
}

function hasCellData(value: unknown): boolean {
  if (value === null || value === undefined) return false;
  return String(value).trim() !== "";
}

function findAttendanceHeader(values: unknown[][]): {
  rowNumber: number;
  empCodeColumnIndex: number;
} {
  const candidates: Array<{ rowNumber: number; empCodeColumnIndex: number }> = [];
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const empCodeColumns = row
      .map((cell, index) =>
        ["empcode", "employeecode"].includes(normalizeHeader(cell))
          ? index
          : -1
      )
      .filter((index) => index >= 0);
    const hasShiftHeader = row.some((cell) =>
      normalizeHeader(cell) === "shift"
    );
    const hasDateHeader = row.some((cell, index) =>
      index >= 5 && hasDateValue(cell)
    );
    if (
      empCodeColumns.length === 1 && empCodeColumns[0] < 23 &&
      (hasShiftHeader || hasDateHeader)
    ) {
      candidates.push({
        rowNumber: rowIndex + 1,
        empCodeColumnIndex: empCodeColumns[0],
      });
    }
  }
  if (candidates.length === 1) return candidates[0];
  throw new HttpError(
    400,
    "Could not uniquely locate the EMPCODE and SHIFT/attendance columns in the first 50 rows.",
  );
}

function spreadsheetColumnName(columnIndex: number): string {
  let value = columnIndex + 1;
  let name = "";
  while (value > 0) {
    const remainder = (value - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    value = Math.floor((value - 1) / 26);
  }
  return name;
}

function nextAvailableRowIndex(table: EmployeeTable): number {
  for (let index = table.values.length - 1; index > table.headerRowIndex; index--) {
    if ((table.values[index] || []).some(hasCellData)) return index + 1;
  }
  return table.headerRowIndex + 1;
}

function hasDateValue(value: unknown): boolean {
  if (typeof value === "number") return Number.isFinite(value);
  if (typeof value !== "string") return false;
  const text = value.trim();
  if (!text) return false;

  const isValidDate = (year: number, month: number, day: number) => {
    const date = new Date(Date.UTC(year, month - 1, day));
    return date.getUTCFullYear() === year &&
      date.getUTCMonth() === month - 1 &&
      date.getUTCDate() === day;
  };
  const isoDate = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (isoDate) {
    return isValidDate(Number(isoDate[1]), Number(isoDate[2]), Number(isoDate[3]));
  }
  const localeDate = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
  if (localeDate) {
    const first = Number(localeDate[1]);
    const second = Number(localeDate[2]);
    const parsedYear = Number(localeDate[3]);
    const year = parsedYear < 100 ? parsedYear + 2000 : parsedYear;
    return isValidDate(year, first, second) ||
      isValidDate(year, second, first);
  }
  return !Number.isNaN(Date.parse(text));
}

function attendanceHeaderDateSerial(value: unknown): number | null {
  if (typeof value === "number" && Number.isFinite(value)) {
    return Math.floor(value);
  }
  if (typeof value !== "string") return null;

  const text = value.trim();
  const toSerial = (year: number, month: number, day: number) => {
    const date = new Date(Date.UTC(year, month - 1, day));
    if (
      date.getUTCFullYear() !== year ||
      date.getUTCMonth() !== month - 1 ||
      date.getUTCDate() !== day
    ) {
      return null;
    }
    return (date.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000;
  };
  const isoDate = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(text);
  if (isoDate) {
    return toSerial(Number(isoDate[1]), Number(isoDate[2]), Number(isoDate[3]));
  }

  const localeDate = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(text);
  if (localeDate) {
    const first = Number(localeDate[1]);
    const second = Number(localeDate[2]);
    const year = Number(localeDate[3]);
    return first > 12
      ? toSerial(year, second, first)
      : toSerial(year, first, second);
  }

  const monthNames = [
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
    "july",
    "august",
    "september",
    "october",
    "november",
    "december",
  ];
  let namedDate = /^([a-z]+)[\s,./-]+(\d{1,2}),?[\s,./-]+(\d{4})(?:$|\s.*)/i
    .exec(text);
  if (!namedDate) {
    namedDate = /^(\d{1,2})[\s,./-]+([a-z]+),?[\s,./-]+(\d{4})(?:$|\s.*)/i
      .exec(text);
  }
  if (!namedDate) return null;

  const monthName = (
    /^[a-z]/i.test(namedDate[1]) ? namedDate[1] : namedDate[2]
  ).toLowerCase();
  const month = monthNames.findIndex((name) =>
    monthName.length >= 3 && name.startsWith(monthName)
  ) + 1;
  const day = Number(/^[a-z]/i.test(namedDate[1]) ? namedDate[2] : namedDate[1]);
  const year = Number(namedDate[3]);
  return month ? toSerial(year, month, day) : null;
}

function inactiveTransferColumnIndexes(table: EmployeeTable) {
  const findUniqueColumn = (matches: boolean[]) => {
    const indexes = matches
      .map((matchesHeader, index) => matchesHeader ? index : -1)
      .filter((index) => index >= 0);
    return indexes.length === 1 ? indexes[0] : -1;
  };
  return {
    status: findUniqueColumn(table.headers.map((header) =>
      normalizeHeader(header) === "status"
    )),
    lastDay: findUniqueColumn(table.headers.map((header) =>
      normalizeHeader(header) === "lastday"
    )),
    percentage: findUniqueColumn(table.headers.map((header) =>
      String(header).trim() === "%"
    )),
    transferStatus: findUniqueColumn(table.headers.map((header) =>
      normalizeHeader(header) === "transferstatus"
    )),
    coordinatorRemarks: findUniqueColumn(table.headers.map((header) =>
      normalizeHeader(header) === "coorremarks"
    )),
  };
}

function inactiveTransferRequirements(
  row: unknown[],
  columns: ReturnType<typeof inactiveTransferColumnIndexes>,
): string[] {
  const missing: string[] = [];
  if (columns.status < 0) missing.push("STATUS column");
  else {
    const status = String(row[columns.status] ?? "").trim().toLowerCase();
    if (status !== "inactive" && status !== "awol") {
      missing.push("STATUS must be INACTIVE or AWOL");
    }
  }
  if (columns.lastDay < 0) missing.push("LAST DAY column");
  else if (!hasDateValue(row[columns.lastDay])) missing.push("LAST DAY date");
  if (columns.percentage < 0) missing.push("% column");
  if (columns.transferStatus < 0) missing.push("TRANSFER STATUS column");
  else if (!hasCellData(row[columns.transferStatus])) {
    missing.push("TRANSFER STATUS value");
  }
  if (columns.coordinatorRemarks < 0) missing.push("COOR REMARKS column");
  else if (!hasCellData(row[columns.coordinatorRemarks])) {
    missing.push("COOR REMARKS value");
  }
  return missing;
}

function evaluateTransferEligibility(table: EmployeeTable, empCode: string) {
  const rowIndex = uniqueEmployeeRow(table, empCode);
  const row = table.values[rowIndex] || [];
  const columns = inactiveTransferColumnIndexes(table);
  return {
    rowIndex,
    requirements: inactiveTransferRequirements(row, columns),
  };
}

async function waitForFormulaTransferValues(
  spreadsheetId: string,
  sheetName: string,
  empCode: string,
  initialTable: EmployeeTable,
  forceRefresh: boolean,
): Promise<{
  table: EmployeeTable;
  rowIndex: number;
  requirements: string[];
}> {
  const formulaRequirements = new Set([
    "TRANSFER STATUS value",
    "COOR REMARKS value",
  ]);
  const retryDelays = [250, 500, 750];
  let table = initialTable;
  let eligibility = evaluateTransferEligibility(table, empCode);
  for (let attempt = 0; attempt < retryDelays.length; attempt++) {
    const formulaValuesMissing = eligibility.requirements.some((requirement) =>
      formulaRequirements.has(requirement)
    );
    if (attempt > 0 && !formulaValuesMissing) break;
    if (attempt === 0 && !forceRefresh && !formulaValuesMissing) break;
    const delay = retryDelays[attempt];
    await new Promise<void>((resolve) => setTimeout(resolve, delay));
    table = await getEmployeeTable(spreadsheetId, sheetName);
    eligibility = evaluateTransferEligibility(table, empCode);
  }
  return { table, ...eligibility };
}

function transferHeaderKey(header: string): string {
  const value = String(header ?? "").trim();
  return value === "%" ? "percentage" : normalizeHeader(value);
}

function transferColumnMappings(
  sourceHeaders: string[],
  destinationHeaders: string[],
): Array<{ sourceIndex: number; destinationIndex: number }> {
  const destinationIndexes = new Map<string, number>();
  destinationHeaders.forEach((header, index) => {
    const key = transferHeaderKey(header);
    if (!key) return;
    destinationIndexes.set(key, destinationIndexes.has(key) ? -1 : index);
  });

  const sourceKeys = new Set<string>();
  return sourceHeaders.map((header, sourceIndex) => {
    const key = transferHeaderKey(header);
    if (!key) {
      if (
        sourceHeaders.length === destinationHeaders.length &&
        !transferHeaderKey(destinationHeaders[sourceIndex])
      ) {
        return { sourceIndex, destinationIndex: sourceIndex };
      }
      throw new HttpError(
        400,
        "A MANNING column has no matching header in INACTIVE.",
      );
    }
    if (sourceKeys.has(key)) {
      throw new HttpError(
        400,
        `The MANNING sheet has duplicate "${header}" columns.`,
      );
    }
    sourceKeys.add(key);
    const destinationIndex = destinationIndexes.get(key);
    if (destinationIndex === undefined || destinationIndex < 0) {
      throw new HttpError(
        400,
        `Could not uniquely match the "${header}" column in INACTIVE.`,
      );
    }
    return { sourceIndex, destinationIndex };
  });
}

async function getDropdownOptions(
  spreadsheetName: string,
): Promise<DropdownOptions> {
  const areaAssignments =
    areaAssignmentsBySpreadsheetName[normalizeHeader(spreadsheetName)];
  if (!areaAssignments) {
    throw new HttpError(
      400,
      `No area-assignment choices are configured for the spreadsheet "${spreadsheetName}".`,
    );
  }
  try {
    const positionResult = await googleApi(
      `spreadsheets/${
        encodeURIComponent(lookupSpreadsheetId)
      }/values/${sheetRange("DATA", "A3:A")}`,
    );
    const toUniqueOptions = (values: unknown): string[] => {
      if (!Array.isArray(values)) return [];
      return [...new Set(values.flatMap((row) => {
        if (!Array.isArray(row) || row[0] === null || row[0] === undefined) return [];
        const value = String(row[0]).trim();
        return value ? [value] : [];
      }))];
    };
    return {
      areaAssignments,
      positions: toUniqueOptions(positionResult.values),
    };
  } catch (error) {
    const message = error instanceof Error
      ? error.message
      : "Could not read the reference spreadsheet.";
    throw new HttpError(
      502,
      `Could not load dropdown values from the reference spreadsheet. Make sure the Google service account can access it. ${message}`,
    );
  }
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
      .select("category, spreadsheet_id, spreadsheet_name, sheet_name, allowed_sheets")
      .eq("user_id", user.id);
    if (assignmentError) {
      throw new HttpError(500, "Could not load your dashboard assignments.");
    }
    const requestedCategory = typeof body.category === "string"
      ? body.category.trim()
      : "";
    const requestedSpreadsheetId = typeof body.spreadsheetId === "string"
      ? body.spreadsheetId.trim()
      : "";
    const categoryAssignments = requestedCategory
      ? (assignments || []).filter((item) => item.category === requestedCategory)
      : assignments || [];
    let assignment = requestedSpreadsheetId
      ? categoryAssignments.find((item) =>
        item.spreadsheet_id === requestedSpreadsheetId
      )
      : categoryAssignments.length === 1
      ? categoryAssignments[0]
      : null;
    if (!assignment && !requestedCategory && !requestedSpreadsheetId) {
      assignment = assignments?.length === 1 ? assignments[0] : null;
    }
    if (!assignment) {
      throw new HttpError(
        403,
        "No matching spreadsheet is assigned for the selected dashboard.",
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
      ![
        "metadata",
        "values",
        "options",
        "dropdownOptions",
        "dropdownOptionAdd",
        "dropdownOptionDelete",
        "manningSummaryLoad",
        "manningSummarySave",
        "append",
        "update",
        "delete",
        "plantillaRowAppend",
        "plantillaRowUpdate",
        "plantillaRowDelete",
        "attendanceRelieverRowAppend",
        "attendanceRelieverRowUpdate",
        "attendanceRelieverRowDelete",
        "attendanceCellUpdate",
        "tardinessRowUpdate",
        "tardinessRowAppend",
        "absentRowAppend",
        "idrRowAppend",
        "momCellUpdate",
        "momAppend",
        "momAdvance",
        "tardinessEmployeeLookup",
        "leaveEmployeeLookup",
        "leaveRowAppend",
        "leaveRowUpdate",
        "leaveRowDelete",
        "masterlistFields",
        "masterlistRegularize",
        "masterlistRowAppend",
        "masterlistRowUpdate",
        "masterlistInactiveRowUpdate",
        "mikaDataReplace",
      ]
        .includes(action)
    ) {
      throw new HttpError(400, "Unsupported spreadsheet action.");
    }
    if (action === "manningSummaryLoad") {
      const { data, error } = await adminClient
        .from("shared_manning_summaries")
        .select("summary")
        .eq("user_id", user.id)
        .maybeSingle();
      if (error) {
        throw new HttpError(500, "Could not load the shared Manning summary.");
      }
      return jsonResponse({ summary: data?.summary || {} });
    }
    if (action === "manningSummarySave") {
      const summary = validateManningSummary(body.summary);
      if (JSON.stringify(summary).length > 100_000) {
        throw new HttpError(400, "The shared Manning summary is too large.");
      }
      const { error } = await adminClient
        .from("shared_manning_summaries")
        .upsert({
          user_id: user.id,
          summary,
          updated_at: new Date().toISOString(),
        }, { onConflict: "user_id" });
      if (error) {
        throw new HttpError(500, "Could not save the shared Manning summary.");
      }
      return jsonResponse({ saved: true });
    }
    if (
      action === "dropdownOptions" ||
      action === "dropdownOptionAdd" ||
      action === "dropdownOptionDelete"
    ) {
      const category = normalizeHeader(assignment.category);
      const allowedFields = dashboardDropdownFields[category];
      if (!allowedFields) {
        if (action === "dropdownOptions") {
          return jsonResponse({ options: {} });
        }
        throw new HttpError(403, "Dropdown options are not enabled for this dashboard.");
      }
      if (action === "dropdownOptionAdd" || action === "dropdownOptionDelete") {
        const field = normalizeHeader(body.field);
        if (!allowedFields.has(field)) {
          throw new HttpError(400, "Choose a supported dropdown field.");
        }
        if (typeof body.value !== "string") {
          throw new HttpError(400, "Enter a dropdown option.");
        }
        const value = body.value.trim().replace(/\s+/g, " ").toUpperCase();
        if (!value || value.length > 200) {
          throw new HttpError(400, "Dropdown options must contain 1 to 200 characters.");
        }
        if (action === "dropdownOptionAdd") {
          await addDashboardDropdownOption(
            category,
            assignment.spreadsheet_id,
            field,
            value,
          );
        } else {
          await hideDashboardDropdownOption(
            category,
            assignment.spreadsheet_id,
            field,
            value,
          );
        }
        return jsonResponse({ field, value });
      }
      return jsonResponse(
        await getDashboardDropdownOptions(category, assignment.spreadsheet_id),
      );
    }
    if (
      action === "attendanceCellUpdate" &&
      normalizeHeader(assignment.category) !== "attendance"
    ) {
      throw new HttpError(
        403,
        "Attendance cell editing is only available in the ATTENDANCE dashboard.",
      );
    }
    if (
      ["momCellUpdate", "momAppend", "momAdvance"].includes(action) &&
      normalizeHeader(assignment.category) !== "dashboard1"
    ) {
      throw new HttpError(
        403,
        "M.O.M editing is only available in the DASHBOARD 1 assignment.",
      );
    }
    if (
      [
        "tardinessRowUpdate",
        "tardinessRowAppend",
        "absentRowAppend",
      ].includes(action) &&
      !["dashboard2", "dashboard3"].includes(
        normalizeHeader(assignment.category),
      )
    ) {
      throw new HttpError(
        403,
        "Monitoring entries can only be added or edited in the TARDINESS or ABSENT MONITORING dashboards.",
      );
    }
    if (
      action === "tardinessEmployeeLookup" &&
      !["dashboard2", "dashboard3", "dashboard5", "manning", "masterlist"].includes(
        normalizeHeader(assignment.category),
      )
    ) {
      throw new HttpError(
        403,
        "Employee lookup is not available in this dashboard.",
      );
    }
    if (
      action === "idrRowAppend" &&
      normalizeHeader(assignment.category) !== "dashboard5"
    ) {
      throw new HttpError(
        403,
        "IDR entries can only be added in the INCIDENT DEVIATION REPORT dashboard.",
      );
    }
    if (
      [
        "plantillaRowAppend",
        "plantillaRowUpdate",
        "plantillaRowDelete",
      ].includes(action) &&
      normalizeHeader(assignment.category) !== "manning"
    ) {
      throw new HttpError(
        403,
        "PLANTILLA row editing is only available in the PLANTILLA dashboard.",
      );
    }
    if (
      action === "absentRowAppend" &&
      normalizeHeader(assignment.category) !== "dashboard3"
    ) {
      throw new HttpError(
        403,
        "Absent entries can only be added in the ABSENT MONITORING dashboard.",
      );
    }
    if (
      [
        "masterlistFields",
        "masterlistRegularize",
        "masterlistRowAppend",
        "masterlistRowUpdate",
        "masterlistInactiveRowUpdate",
        "mikaDataReplace",
      ].includes(action) &&
      normalizeHeader(assignment.category) !== "masterlist"
    ) {
      throw new HttpError(
        403,
        "Masterlist entries can only be added in the MASTERLIST dashboard.",
      );
    }
    if (
      [
        "leaveEmployeeLookup",
        "leaveRowAppend",
        "leaveRowUpdate",
        "leaveRowDelete",
      ].includes(action) &&
      normalizeHeader(assignment.category) !== "leavemonitoring"
    ) {
      throw new HttpError(
        403,
        "Leave entries can only be looked up or edited in the LEAVE MONITORING dashboard.",
      );
    }
    const spreadsheetId = assignment.spreadsheet_id;
    const assignedSheetNames: string[] =
      Array.isArray(assignment.allowed_sheets) &&
        assignment.allowed_sheets.length
        ? assignment.allowed_sheets
        : [assignment.sheet_name];
    const isSilMasterlistAssignment =
      normalizeHeader(assignment.category) === "sil" &&
      normalizeHeader(assignment.spreadsheet_name) ===
        "greatsolomonmasterlist2026";
    const allowedSheetNames = isSilMasterlistAssignment
      ? assignedSheetNames.filter((sheetName) =>
        normalizeHeader(sheetName) !== "separated"
      )
      : assignedSheetNames;

    if (action === "options") {
      if (
        normalizeHeader(assignment.category) !== "manning" ||
        !allowedSheetNames.some(isWritableSheetName)
      ) {
        throw new HttpError(
          403,
          "Dropdown options are only available for MANNING assignments.",
        );
      }
      return jsonResponse(
        await getDropdownOptions(
          assignment.spreadsheet_name || assignment.spreadsheet_id,
        ),
      );
    }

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
      [
        "leaveEmployeeLookup",
        "leaveRowAppend",
        "leaveRowUpdate",
        "leaveRowDelete",
      ].includes(action) &&
      normalizeHeader(sheetName) !== "leavemonitoring"
    ) {
      throw new HttpError(
        403,
        "Leave entries can only be accessed in the LEAVE MONITORING tab.",
      );
    }
    if (
      [
        "masterlistFields",
        "masterlistRegularize",
        "masterlistRowAppend",
        "masterlistRowUpdate",
        "masterlistInactiveRowUpdate",
        "mikaDataReplace",
      ].includes(action) &&
      normalizeHeader(sheetName) !== "masterlisttemplate"
    ) {
      throw new HttpError(
        403,
        "Masterlist entries can only be added to the MASTERLIST TEMPLATE sheet.",
      );
    }
    if (
      ["append", "update", "delete"].includes(action) &&
      (
        normalizeHeader(assignment.category) !== "manning" ||
        !isWritableSheetName(sheetName)
      )
    ) {
      throw new HttpError(
        403,
        "Editing and deletion are only allowed in the MANNING dashboard on the MANNING tab.",
      );
    }
    const isPlantillaCrossTrainingSheet =
      normalizeHeader(assignment.category) === "manning" &&
      normalizeHeader(assignment.spreadsheet_name) === "mainfile" &&
      normalizeHeader(sheetName) === "attendancecrosstraining";
    if (
      [
        "plantillaRowAppend",
        "plantillaRowUpdate",
        "plantillaRowDelete",
      ].includes(action) &&
      !isPlantillaCrossTrainingSheet
    ) {
      throw new HttpError(
        403,
        "Row editing is only available on the MAIN FILE ATTENDANCE CROSS TRAINING tab.",
      );
    }
    const isPlantillaAttendanceRelieverSheet =
      normalizeHeader(assignment.category) === "manning" &&
      normalizeHeader(assignment.spreadsheet_name) === "mainfile" &&
      normalizeHeader(sheetName) === "attendancereliever";
    if (
      [
        "attendanceRelieverRowAppend",
        "attendanceRelieverRowUpdate",
        "attendanceRelieverRowDelete",
      ].includes(action) &&
      !isPlantillaAttendanceRelieverSheet
    ) {
      throw new HttpError(
        403,
        "Row editing is only available on the MAIN FILE ATTENDANCE RELIEVER tab.",
      );
    }
    if (action === "mikaDataReplace") {
      const uploadRows = validateMikaUploadRows(body.rows);
      const targetMetadata = await getDashboardSpreadsheet(
        mikaUploadSpreadsheetId,
      );
      const mikaSheets = (targetMetadata.sheets || []).filter((item) =>
        ["mika", "mikasheet"].includes(
          normalizeHeader(item.properties?.title),
        )
      );
      if (mikaSheets.length !== 1) {
        throw new HttpError(
          404,
          'Could not uniquely find the "MIKA" tab in the upload spreadsheet.',
        );
      }
      const mikaSheet = mikaSheets[0].properties;
      const mikaSheetId = mikaSheet?.sheetId;
      const gridRowCount = mikaSheet?.gridProperties?.rowCount;
      const mikaSheetName = mikaSheet?.title;
      if (
        typeof mikaSheetId !== "number" ||
        typeof gridRowCount !== "number" ||
        !mikaSheetName
      ) {
        throw new HttpError(500, "Could not read the MIKA sheet details.");
      }

      const oldValuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(mikaUploadSpreadsheetId)}/values/${
          sheetRange(mikaSheetName, "A3:F")
        }`,
      );
      const oldValues = Array.isArray(oldValuesResult.values)
        ? oldValuesResult.values as unknown[][]
        : [];
      const rowsToReplace = Math.max(oldValues.length, uploadRows.length);
      const requiredRowCount = uploadRows.length + 2;
      const requests: Record<string, unknown>[] = [];
      if (requiredRowCount > gridRowCount) {
        requests.push({
          appendDimension: {
            sheetId: mikaSheetId,
            dimension: "ROWS",
            length: requiredRowCount - gridRowCount,
          },
        });
      }
      requests.push({
        repeatCell: {
          range: {
            sheetId: mikaSheetId,
            startRowIndex: 2,
            endRowIndex: 2 + rowsToReplace,
            startColumnIndex: 0,
            endColumnIndex: 6,
          },
          cell: {},
          fields: "userEnteredValue",
        },
      });
      requests.push({
        updateCells: {
          start: {
            sheetId: mikaSheetId,
            rowIndex: 2,
            columnIndex: 0,
          },
          rows: uploadRows.map((row) => ({
            values: row.map((value) =>
              value ? { userEnteredValue: { stringValue: value } } : {}
            ),
          })),
          fields: "userEnteredValue",
        },
      });
      await googleApi(
        `spreadsheets/${encodeURIComponent(mikaUploadSpreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({
        updatedRows: uploadRows.length,
        range: "MIKA!A3:F",
      });
    }

    const metadata = await getDashboardSpreadsheet(spreadsheetId);
    const sheet = findSheet(metadata, sheetName);

    if (action === "leaveEmployeeLookup") {
      const empCode = requireEmployeeCode(body.empCode);
      return jsonResponse(await findLeaveMonitoringEmployee(empCode));
    }

    if (
      [
        "leaveRowAppend",
        "leaveRowUpdate",
        "leaveRowDelete",
      ].includes(action)
    ) {
      const table = await getEmployeeTable(
        spreadsheetId,
        sheetName,
        "A1:O10000",
      );
      const columnIndexes = getLeaveMonitoringColumnIndexes(table);
      const columnIndex = (field: string): number => {
        const index = columnIndexes.get(field);
        if (index === undefined) {
          throw new HttpError(400, `The ${field.toUpperCase()} column is missing.`);
        }
        return index;
      };
      const sheetId = sheet.sheetId;
      const gridRowCount = sheet.gridProperties?.rowCount;
      if (typeof gridRowCount !== "number") {
        throw new HttpError(500, "Could not read the LEAVE MONITORING tab dimensions.");
      }

      if (action === "leaveRowDelete" || action === "leaveRowUpdate") {
        if (
          !Number.isInteger(body.rowNumber) ||
          (body.rowNumber as number) <= table.headerRowIndex + 1
        ) {
          throw new HttpError(400, "Choose a valid leave entry row.");
        }
        const rowNumber = body.rowNumber as number;
        const rowIndex = rowNumber - 1;
        const currentRow = table.values[rowIndex];
        if (!currentRow) {
          throw new HttpError(404, "That leave entry row was not found.");
        }
        const expectedEmpCode = requireEmployeeCode(body.empCode);
        const actualEmpCode = String(
          currentRow[columnIndex("empcode")] ?? "",
        ).trim().toUpperCase();
        if (actualEmpCode !== expectedEmpCode) {
          throw new HttpError(
            409,
            "That leave entry has changed. Refresh the table and try again.",
          );
        }

        if (action === "leaveRowDelete") {
          if (rowIndex >= gridRowCount) {
            throw new HttpError(404, "That leave entry row is outside the tab.");
          }
          const deleteRequests: Record<string, unknown>[] = [{
            deleteDimension: {
              range: {
                sheetId,
                dimension: "ROWS",
                startIndex: rowIndex,
                endIndex: rowIndex + 1,
              },
            },
          }];
          let serialNumber = 1;
          for (
            let currentIndex = table.headerRowIndex + 1;
            currentIndex < table.values.length;
            currentIndex++
          ) {
            if (currentIndex === rowIndex) continue;
            if (!(table.values[currentIndex] || []).some(hasCellData)) continue;
            const targetIndex = currentIndex > rowIndex
              ? currentIndex - 1
              : currentIndex;
            deleteRequests.push({
              updateCells: {
                range: {
                  sheetId,
                  startRowIndex: targetIndex,
                  endRowIndex: targetIndex + 1,
                  startColumnIndex: columnIndex("no"),
                  endColumnIndex: columnIndex("no") + 1,
                },
                rows: [{
                  values: [{ userEnteredValue: { numberValue: serialNumber } }],
                }],
                fields: "userEnteredValue",
              },
            });
            serialNumber += 1;
          }
          await googleApi(
            `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
            {
              method: "POST",
              body: JSON.stringify({ requests: deleteRequests }),
            },
          );
          return jsonResponse({ deleted: true, rowNumber });
        }
      }

      const isAppend = action === "leaveRowAppend";
      const dropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const changes = parseChanges(
        body.changes,
        leaveMonitoringEditableFields,
        dropdownOptions.options,
        dropdownOptions.hiddenOptions,
      );
      const leaveDropdownDefaults: Record<string, string[]> = {
        leavetype: leaveMonitoringLeaveTypes,
        approvebyint: leaveMonitoringApprovers,
      };
      for (const change of changes) {
        const defaults = leaveDropdownDefaults[change.field];
        if (!defaults || !change.value) continue;
        const availableOptions = getActiveDropdownValues(
          change.field,
          defaults,
          dropdownOptions,
        );
        if (
          !availableOptions.some((option) =>
            option.trim().toUpperCase() === change.value.trim().toUpperCase()
          )
        ) {
          throw new HttpError(
            400,
            `Choose an available ${leaveMonitoringHeaders[columnIndex(change.field)]} option.`,
          );
        }
      }
      if (!isAppend && !changes.length) {
        return jsonResponse({ unchanged: true });
      }
      const changesByField = new Map(
        changes.map(({ field, value }) => [field, value]),
      );
      let rowIndex = isAppend
        ? nextAvailableRowIndex(table)
        : (body.rowNumber as number) - 1;
      const currentRow = isAppend ? [] : table.values[rowIndex] || [];
      const getValue = (field: string): string => {
        if (changesByField.has(field)) return changesByField.get(field)!;
        return String(currentRow[columnIndex(field)] ?? "").trim();
      };
      const employeeCode = requireEmployeeCode(getValue("empcode"));
      let employeeDetails: {
        fullname: string;
        sectionbldg: string;
        position: string;
      } | null = null;
      if (isAppend || changesByField.has("empcode")) {
        const lookup = await findLeaveMonitoringEmployee(employeeCode);
        if (!lookup.found) {
          throw new HttpError(
            404,
            `Employee code "${employeeCode}" was not found in MASTERLIST TEMPLATE.`,
          );
        }
        employeeDetails = lookup.employee;
        changesByField.set("fullname", employeeDetails.fullname.toUpperCase());
        changesByField.set(
          "sectionbldg",
          employeeDetails.sectionbldg.toUpperCase(),
        );
        changesByField.set("position", employeeDetails.position.toUpperCase());
      }
      const requiredFields = [
        "empcode",
        "fullname",
        "sectionbldg",
        "position",
        "leavetype",
        "datefiled",
        "leavestart",
        "leaveend",
        "status",
      ];
      for (const field of requiredFields) {
        if (!getValue(field)) {
          throw new HttpError(
            400,
            `Enter ${leaveMonitoringHeaders[columnIndex(field)]}.`,
          );
        }
      }

      const dateSerial = (field: string): number => {
        if (isAppend || changesByField.has(field)) {
          return masterlistDateSerial(getValue(field));
        }
        const serial = attendanceHeaderDateSerial(
          currentRow[columnIndex(field)],
        );
        if (serial === null) {
          throw new HttpError(
            400,
            `Enter a valid ${leaveMonitoringHeaders[columnIndex(field)]}.`,
          );
        }
        return serial;
      };
      const dateFiledSerial = dateSerial("datefiled");
      const leaveStartSerial = dateSerial("leavestart");
      const leaveEndSerial = dateSerial("leaveend");
      if (leaveEndSerial < leaveStartSerial) {
        throw new HttpError(400, "LEAVE END must be on or after LEAVE START.");
      }
      const leaveDays = leaveEndSerial - leaveStartSerial + 1;
      const status = getValue("status").trim().toUpperCase();
      if (!leaveMonitoringStatusOptions.has(status)) {
        throw new HttpError(400, "Choose a valid leave status.");
      }
      changesByField.set("status", status);

      const dateSerials = new Map([
        ["datefiled", dateFiledSerial],
        ["leavestart", leaveStartSerial],
        ["leaveend", leaveEndSerial],
      ]);
      const dateFields = new Set(dateSerials.keys());
      const dateFormat = {
        numberFormat: { type: "DATE", pattern: "yyyy-mm-dd" },
      };
      const requests: Record<string, unknown>[] = [];
      if (isAppend) {
        if (rowIndex >= gridRowCount) {
          requests.push({
            appendDimension: {
              sheetId,
              dimension: "ROWS",
              length: rowIndex + 1 - gridRowCount,
            },
          });
        }
        const serialNumber = table.values
          .slice(table.headerRowIndex + 1)
          .filter((row) => row.some(hasCellData)).length + 1;
        const rowValues = leaveMonitoringHeaders.map((header) => {
          const field = normalizeHeader(header);
          if (field === "no") {
            return { userEnteredValue: { numberValue: serialNumber } };
          }
          if (field === "noofdays") {
            return { userEnteredValue: { numberValue: leaveDays } };
          }
          if (dateFields.has(field)) {
            return {
              userEnteredValue: { numberValue: dateSerials.get(field) },
            };
          }
          return {
            userEnteredValue: { stringValue: getValue(field) },
          };
        });
        requests.push({
          updateCells: {
            start: { sheetId, rowIndex, columnIndex: 0 },
            rows: [{ values: rowValues }],
            fields: "userEnteredValue",
          },
        });
      } else {
        changesByField.set("noofdays", String(leaveDays));
        for (const [field, value] of changesByField) {
          const index = columnIndex(field);
          const userEnteredValue = field === "noofdays"
            ? { numberValue: leaveDays }
            : dateFields.has(field)
            ? { numberValue: dateSerials.get(field) }
            : { stringValue: value };
          requests.push({
            updateCells: {
              range: {
                sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: index,
                endColumnIndex: index + 1,
              },
              rows: [{ values: [{ userEnteredValue }] }],
              fields: "userEnteredValue",
            },
          });
        }
      }
      for (const field of dateSerials.keys()) {
        const index = columnIndex(field);
        requests.push({
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: index,
              endColumnIndex: index + 1,
            },
            cell: { userEnteredFormat: dateFormat },
            fields: "userEnteredFormat.numberFormat",
          },
        });
      }
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({
        saved: true,
        rowNumber: rowIndex + 1,
        ...(employeeDetails ? { employee: employeeDetails } : {}),
      });
    }

    if (
      action === "attendanceRelieverRowAppend" ||
      action === "attendanceRelieverRowUpdate" ||
      action === "attendanceRelieverRowDelete"
    ) {
      const sheetLabel = "ATTENDANCE RELIEVER";
      const table = await getEmployeeTable(
        spreadsheetId,
        sheetName,
        "A1:ZZ10000",
      );
      const empCodeColumnIndex = plantillaColumnIndex(
        table,
        ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
        "EMPCODE",
        sheetLabel,
      );
      const fullNameColumnIndex = plantillaColumnIndex(
        table,
        ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
        "FULL NAME",
        sheetLabel,
      );
      const areaColumnIndex = plantillaColumnIndex(
        table,
        ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
        "AREA ASSIGNMENT/SECTION",
        sheetLabel,
      );
      const positionColumnIndex = plantillaColumnIndex(
        table,
        ["POSITION"],
        "POSITION",
        sheetLabel,
      );
      const statusColumnIndex = optionalPlantillaColumnIndex(
        table,
        ["STATUS"],
        "STATUS",
        sheetLabel,
      );
      const postingColumnIndex = optionalPlantillaColumnIndex(
        table,
        ["POSTING/NON-POSTING", "POSTING"],
        "POSTING/NON-POSTING",
        sheetLabel,
      );
      const editableColumnIndexes = new Map<string, number>([
        ["areaassignmentsection", areaColumnIndex],
        ["position", positionColumnIndex],
      ]);
      if (statusColumnIndex >= 0) {
        editableColumnIndexes.set("status", statusColumnIndex);
      }
      if (postingColumnIndex >= 0) {
        editableColumnIndexes.set("posting", postingColumnIndex);
      }

      if (action === "attendanceRelieverRowAppend") {
        const changes = parsePlantillaRowChanges(
          body.changes,
          new Set([
            "empcode",
            "fullname",
            ...editableColumnIndexes.keys(),
          ]),
        );
        const valueFor = (field: string) =>
          changes.find((change) => change.field === field)?.value || "";
        const empCode = requireEmployeeCode(valueFor("empcode"));
        const fullname = valueFor("fullname");
        const area = valueFor("areaassignmentsection");
        const position = valueFor("position");
        const status = valueFor("status");
        const posting = valueFor("posting");
        if (
          !fullname ||
          !area ||
          !position ||
          (statusColumnIndex >= 0 && !status) ||
          (postingColumnIndex >= 0 && !posting)
        ) {
          throw new HttpError(
            400,
            "FULL NAME, AREA ASSIGNMENT/SECTION, POSITION, and any available STATUS or POSTING fields are required.",
          );
        }
        if (matchingEmployeeRows(table, empCode).length) {
          throw new HttpError(409, "That EMPCODE is already in use.");
        }
        const rowIndex = table.values.length;
        const rowCount = sheet.gridProperties?.rowCount;
        if (typeof rowCount !== "number") {
          throw new HttpError(
            500,
            "Could not determine the ATTENDANCE RELIEVER tab row count.",
          );
        }
        const requests: Record<string, unknown>[] = [];
        if (rowIndex >= rowCount) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "ROWS",
              length: rowIndex - rowCount + 1,
            },
          });
        }
        const valuesToWrite: Array<[number, string]> = [
          [empCodeColumnIndex, empCode],
          [fullNameColumnIndex, fullname],
          [areaColumnIndex, area],
          [positionColumnIndex, position],
        ];
        if (statusColumnIndex >= 0) {
          valuesToWrite.push([statusColumnIndex, status]);
        }
        if (postingColumnIndex >= 0) {
          valuesToWrite.push([postingColumnIndex, posting]);
        }
        for (const [columnIndex, value] of valuesToWrite) {
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: columnIndex,
                endColumnIndex: columnIndex + 1,
              },
              rows: [{ values: [{ userEnteredValue: { stringValue: value } }] }],
              fields: "userEnteredValue",
            },
          });
        }
        const result = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          { method: "POST", body: JSON.stringify({ requests }) },
        );
        return jsonResponse({ ...result, rowNumber: rowIndex + 1 });
      }

      if (action === "attendanceRelieverRowUpdate") {
        const changes = parsePlantillaRowChanges(
          body.changes,
          new Set(editableColumnIndexes.keys()),
        );
        if (changes.some((change) => !change.value)) {
          throw new HttpError(400, "A selected employee field cannot be blank.");
        }
        const empCode = requireEmployeeCode(body.empCode);
        const rowIndex = uniqueEmployeeRow(table, empCode);
        const requests = changes.map((change) => {
          const columnIndex = editableColumnIndexes.get(change.field);
          if (columnIndex === undefined) {
            throw new HttpError(400, "Choose valid employee fields.");
          }
          return {
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: columnIndex,
                endColumnIndex: columnIndex + 1,
              },
              rows: [{
                values: [{
                  userEnteredValue: { stringValue: change.value },
                }],
              }],
              fields: "userEnteredValue",
            },
          };
        });
        const result = requests.length
          ? await googleApi(
            `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
            { method: "POST", body: JSON.stringify({ requests }) },
          )
          : { unchanged: true };
        return jsonResponse(result);
      }

      const empCode = requireEmployeeCode(body.empCode);
      const rowIndex = uniqueEmployeeRow(table, empCode);
      if (empCodeColumnIndex < 1) {
        throw new HttpError(
          400,
          "The ATTENDANCE RELIEVER EMPCODE must be in column B or later to remove data starting in column B.",
        );
      }
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({
            requests: [{
              repeatCell: {
                range: {
                  sheetId: sheet.sheetId,
                  startRowIndex: rowIndex,
                  endRowIndex: rowIndex + 1,
                  startColumnIndex: 1,
                  endColumnIndex: table.headers.length,
                },
                cell: {},
                fields: "userEnteredValue",
              },
            }],
          }),
        },
      );
      return jsonResponse(result);
    }

    if (
      action === "plantillaRowAppend" ||
      action === "plantillaRowUpdate" ||
      action === "plantillaRowDelete"
    ) {
      const table = await getEmployeeTable(
        spreadsheetId,
        sheetName,
        "A1:ZZ10000",
      );
      const empCodeColumnIndex = plantillaColumnIndex(
        table,
        ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
        "EMPCODE",
      );
      const fullNameColumnIndex = plantillaColumnIndex(
        table,
        ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
        "FULL NAME",
      );
      const statusColumnIndex = plantillaColumnIndex(
        table,
        ["STATUS"],
        "STATUS",
      );
      const postingColumnIndex = plantillaColumnIndex(
        table,
        ["POSTING/NON-POSTING", "POSTING"],
        "POSTING/NON-POSTING",
      );
      const areaColumnIndex = plantillaColumnIndex(
        table,
        ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
        "AREA ASSIGNMENT/SECTION",
      );
      const positionColumnIndex = plantillaColumnIndex(
        table,
        ["POSITION"],
        "POSITION",
      );

      if (action === "plantillaRowAppend") {
        const changes = parsePlantillaRowChanges(
          body.changes,
          new Set([
            "empcode",
            "fullname",
            "status",
            "posting",
            "areaassignmentsection",
            "position",
          ]),
        );
        const valueFor = (field: string) =>
          changes.find((change) => change.field === field)?.value || "";
        const empCode = requireEmployeeCode(valueFor("empcode"));
        const fullname = valueFor("fullname");
        const status = valueFor("status");
        const posting = valueFor("posting");
        const area = valueFor("areaassignmentsection");
        const position = valueFor("position");
        if (!fullname || !status || !posting || !area || !position) {
          throw new HttpError(
            400,
            "FULL NAME, STATUS, POSTING/NON-POSTING, AREA ASSIGNMENT/SECTION, and POSITION are required.",
          );
        }
        if (matchingEmployeeRows(table, empCode).length) {
          throw new HttpError(409, "That EMPCODE is already in use.");
        }
        const rowIndex = table.values.length;
        const rowCount = sheet.gridProperties?.rowCount;
        if (typeof rowCount !== "number") {
          throw new HttpError(
            500,
            "Could not determine the ATTENDANCE CROSS TRAINING tab row count.",
          );
        }
        const requests: Record<string, unknown>[] = [];
        if (rowIndex >= rowCount) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "ROWS",
              length: rowIndex - rowCount + 1,
            },
          });
        }
        for (const [columnIndex, value] of [
          [empCodeColumnIndex, empCode],
          [fullNameColumnIndex, fullname],
          [statusColumnIndex, status],
          [postingColumnIndex, posting],
          [areaColumnIndex, area],
          [positionColumnIndex, position],
        ] as Array<[number, string]>) {
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: columnIndex,
                endColumnIndex: columnIndex + 1,
              },
              rows: [{ values: [{ userEnteredValue: { stringValue: value } }] }],
              fields: "userEnteredValue",
            },
          });
        }
        const result = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          { method: "POST", body: JSON.stringify({ requests }) },
        );
        return jsonResponse({ ...result, rowNumber: rowIndex + 1 });
      }

      if (action === "plantillaRowUpdate") {
        const changes = parsePlantillaRowChanges(
          body.changes,
          new Set([
            "status",
            "posting",
            "areaassignmentsection",
            "position",
          ]),
        );
        if (changes.some((change) => !change.value)) {
          throw new HttpError(
            400,
            "A selected employee field cannot be blank.",
          );
        }
        const empCode = requireEmployeeCode(body.empCode);
        const rowIndex = uniqueEmployeeRow(table, empCode);
        const requests = changes.map((change) => ({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: change.field === "position"
                ? positionColumnIndex
                : change.field === "areaassignmentsection"
                ? areaColumnIndex
                : change.field === "posting"
                ? postingColumnIndex
                : statusColumnIndex,
              endColumnIndex: change.field === "position"
                ? positionColumnIndex + 1
                : change.field === "areaassignmentsection"
                ? areaColumnIndex + 1
                : change.field === "posting"
                ? postingColumnIndex + 1
                : statusColumnIndex + 1,
            },
            rows: [{
              values: [{
                userEnteredValue: { stringValue: change.value },
              }],
            }],
            fields: "userEnteredValue",
          },
        }));
        const result = requests.length
          ? await googleApi(
            `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
            { method: "POST", body: JSON.stringify({ requests }) },
          )
          : { unchanged: true };
        return jsonResponse(result);
      }

      const empCode = requireEmployeeCode(body.empCode);
      const rowIndex = uniqueEmployeeRow(table, empCode);
      if (empCodeColumnIndex < 1) {
        throw new HttpError(
          400,
          "The ATTENDANCE CROSS TRAINING EMPCODE must be in column B or later to remove data starting in column B.",
        );
      }
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({
            requests: [{
              repeatCell: {
                range: {
                  sheetId: sheet.sheetId,
                  startRowIndex: rowIndex,
                  endRowIndex: rowIndex + 1,
                  startColumnIndex: 1,
                  endColumnIndex: table.headers.length,
                },
                cell: {},
                fields: "userEnteredValue",
              },
            }],
          }),
        },
      );
      return jsonResponse(result);
    }

    if (
      [
        "masterlistFields",
        "masterlistRegularize",
        "masterlistRowAppend",
        "masterlistRowUpdate",
        "masterlistInactiveRowUpdate",
      ].includes(action)
    ) {
      const table = await getEmployeeTable(
        spreadsheetId,
        sheetName,
        "A1:AQ",
      );
      const headerIndexes = getMasterlistHeaderIndexes(table.headers);
      if (action === "masterlistFields") {
        return jsonResponse({ headers: table.headers });
      }

      if (action === "masterlistRegularize") {
        const today = typeof body.today === "string" ? body.today : "";
        const cutoffSerial = masterlistSixMonthCutoffSerial(today);
        const findColumn = (aliases: string[], label: string) => {
          const matches = table.headers.flatMap((header, index) =>
            aliases.includes(normalizeHeader(header)) ? [index] : []
          );
          if (matches.length !== 1) {
            throw new HttpError(
              400,
              `The MASTERLIST TEMPLATE sheet must contain exactly one ${label} column.`,
            );
          }
          return matches[0];
        };
        const hireDateColumn = findColumn(
          ["datehired", "dateofhire", "hiringdate"],
          "DATE HIRED",
        );
        const statusColumn = findColumn(
          ["empstatus", "employeestatus", "employmentstatus", "status"],
          "EMP STATUS",
        );
        const requests: Record<string, unknown>[] = [];
        for (
          let rowIndex = table.headerRowIndex + 1;
          rowIndex < table.values.length;
          rowIndex++
        ) {
          const row = table.values[rowIndex] || [];
          if (!String(row[table.empCodeColumnIndex] ?? "").trim()) continue;
          const hireDateSerial = attendanceHeaderDateSerial(row[hireDateColumn]);
          if (
            hireDateSerial === null ||
            hireDateSerial > cutoffSerial ||
            String(row[statusColumn] ?? "").trim() === "REGULAR"
          ) {
            continue;
          }
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: statusColumn,
                endColumnIndex: statusColumn + 1,
              },
              rows: [{
                values: [{ userEnteredValue: { stringValue: "REGULAR" } }],
              }],
              fields: "userEnteredValue",
            },
          });
        }
        if (!requests.length) return jsonResponse({ updatedRows: 0 });
        await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({ requests }),
          },
        );
        return jsonResponse({ updatedRows: requests.length });
      }

      if (action === "masterlistRowAppend") {
      if (!Array.isArray(body.changes) || body.changes.length > table.headers.length) {
        throw new HttpError(400, "Choose valid Masterlist fields.");
      }
      const changes: Array<EditableChange & { columnIndex: number }> = [];
      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const sharedDropdownOptions = dashboardDropdownOptions.options;
      const seenFields = new Set<string>();
      for (const entry of body.changes) {
        if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
          throw new HttpError(400, "Each change must contain a field and text value.");
        }
        const change = entry as { field?: unknown; value?: unknown };
        const field = normalizeHeader(change.field);
        const columnIndex = headerIndexes.get(field);
        if (
          !field ||
          !masterlistNewEntryFields.has(field) ||
          field === "no" ||
          columnIndex === undefined ||
          seenFields.has(field)
        ) {
          throw new HttpError(400, "Choose each Masterlist field only once.");
        }
        if (typeof change.value !== "string" || change.value.length > 5000) {
          throw new HttpError(400, "Field values must be text up to 5000 characters.");
        }
        seenFields.add(field);
        const value = change.value.trim();
        if (!value) continue;
        const dropdownField = field === "position"
          ? "position"
          : ["area", "areaassignmentsection", "areaassignment", "section"]
          .includes(field)
          ? "area"
          : field;
        if (
          dashboardDropdownOptions.hiddenOptions[dropdownField]?.includes(
            value.toUpperCase(),
          )
        ) {
          throw new HttpError(400, "Choose an option that is still available.");
        }
        if (
          masterlistStatusFields.has(field) &&
          (
            !masterlistStatusOptions.has(value.toUpperCase()) &&
            !sharedDropdownOptions[field]?.includes(value.toUpperCase()) ||
            dashboardDropdownOptions.hiddenOptions[field]?.includes(
              value.toUpperCase(),
            )
          )
        ) {
          throw new HttpError(400, "Choose a valid EMP STATUS option.");
        }
        changes.push({
          field,
          value: isMasterlistDateField(field)
            ? value
            : field === "empcode"
            ? requireEmployeeCode(value)
            : value.toUpperCase(),
          columnIndex,
        });
      }

      const empCode = requireEmployeeCode(
        changes.find((change) => change.field === "empcode")?.value,
      );
      if (!changes.some((change) => change.field === "fullname")) {
        throw new HttpError(400, "FULL NAME is required when adding a Masterlist entry.");
      }
      if (matchingEmployeeRows(table, empCode).length) {
        throw new HttpError(409, "That EMPCODE is already in use.");
      }

      let lastDataRowIndex = table.headerRowIndex;
      for (
        let rowIndex = table.headerRowIndex + 1;
        rowIndex < table.values.length;
        rowIndex++
      ) {
        const row = table.values[rowIndex] || [];
        const hasEmployeeCode = Boolean(
          String(row[table.empCodeColumnIndex] ?? "").trim(),
        );
        if (hasEmployeeCode) {
          lastDataRowIndex = rowIndex;
        }
      }
      const rowIndex = lastDataRowIndex + 1;
      const rowCount = sheet.gridProperties?.rowCount;
      if (typeof rowCount !== "number") {
        throw new HttpError(
          500,
          "Could not determine the MASTERLIST TEMPLATE sheet row count.",
        );
      }
      const requests: Record<string, unknown>[] = [];
      if (rowIndex >= rowCount) {
        requests.push({
          appendDimension: {
            sheetId: sheet.sheetId,
            dimension: "ROWS",
            length: rowIndex - rowCount + 1,
          },
        });
      }
      for (const change of changes) {
        const isDate = isMasterlistDateField(change.field);
        const userEnteredValue = isDate
          ? { numberValue: masterlistDateSerial(change.value) }
          : { stringValue: change.value };
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: change.columnIndex,
              endColumnIndex: change.columnIndex + 1,
            },
            rows: [{
              values: [{
                userEnteredValue,
                ...(isDate
                  ? {
                    userEnteredFormat: {
                      numberFormat: {
                        type: "DATE",
                        pattern: dashboardDateNumberFormat,
                      },
                    },
                  }
                  : {}),
              }],
            }],
            fields: isDate
              ? "userEnteredValue,userEnteredFormat.numberFormat"
              : "userEnteredValue",
          },
        });
      }
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ ...result, rowNumber: rowIndex + 1 });
      }

      if (!Array.isArray(body.changes) || body.changes.length > table.headers.length) {
        throw new HttpError(400, "Choose valid Masterlist fields.");
      }
      const changes: Array<EditableChange & { columnIndex: number }> = [];
      const editableFields = action === "masterlistInactiveRowUpdate"
        ? masterlistInactiveEditFields
        : masterlistEditFields;
      const dashboardDropdownOptions: DashboardDropdownOptions =
        action === "masterlistRowUpdate"
        ? await getDashboardDropdownOptions(
          normalizeHeader(assignment.category),
          spreadsheetId,
        )
        : { options: {}, hiddenOptions: {} };
      const sharedDropdownOptions = dashboardDropdownOptions.options;
      const seenFields = new Set<string>();
      for (const entry of body.changes) {
        if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
          throw new HttpError(400, "Each change must contain a field and text value.");
        }
        const change = entry as { field?: unknown; value?: unknown };
        const field = normalizeHeader(change.field);
        const columnIndex = headerIndexes.get(field);
        if (
          !field ||
          !editableFields.has(field) ||
          field === "no" ||
          field === "empcode" ||
          columnIndex === undefined ||
          seenFields.has(field)
        ) {
          throw new HttpError(400, "Choose each editable Masterlist field only once.");
        }
        if (typeof change.value !== "string" || change.value.length > 5000) {
          throw new HttpError(400, "Field values must be text up to 5000 characters.");
        }
        seenFields.add(field);
        const value = change.value.trim();
        const dropdownField = field === "position"
          ? "position"
          : ["area", "areaassignmentsection", "areaassignment", "section"]
          .includes(field)
          ? "area"
          : field;
        if (
          action === "masterlistRowUpdate" &&
          dashboardDropdownOptions.hiddenOptions[dropdownField]?.includes(
            value.toUpperCase(),
          )
        ) {
          throw new HttpError(400, "Choose an option that is still available.");
        }
        if (
          action === "masterlistRowUpdate" &&
          masterlistStatusFields.has(field) &&
          (
            !masterlistStatusOptions.has(value.toUpperCase()) &&
            !sharedDropdownOptions[field]?.includes(value.toUpperCase()) ||
            dashboardDropdownOptions.hiddenOptions[field]?.includes(
              value.toUpperCase(),
            )
          )
        ) {
          throw new HttpError(400, "Choose a valid EMP STATUS option.");
        }
        changes.push({
          field,
          value: isMasterlistDateField(field) ? value : value.toUpperCase(),
          columnIndex,
        });
      }

      const empCode = requireEmployeeCode(body.empCode);
      const matches = matchingEmployeeRows(table, empCode);
      if (matches.length !== 1) {
        throw new HttpError(
          matches.length ? 409 : 404,
          matches.length
            ? "That EMPCODE matches more than one Masterlist entry."
            : "That Masterlist entry could not be found.",
        );
      }
      const rowIndex = matches[0];
      if (!changes.length) return jsonResponse({ unchanged: true });
      const requests = changes.map((change) => {
        const isDate = isMasterlistDateField(change.field);
        const userEnteredValue = !change.value
          ? { stringValue: "" }
          : isDate
          ? { numberValue: masterlistDateSerial(change.value) }
          : { stringValue: change.value };
        return {
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: change.columnIndex,
              endColumnIndex: change.columnIndex + 1,
            },
            rows: [{
              values: [{
                userEnteredValue,
                ...(isDate && change.value
                  ? {
                    userEnteredFormat: {
                      numberFormat: {
                        type: "DATE",
                        pattern: dashboardDateNumberFormat,
                      },
                    },
                  }
                  : {}),
              }],
            }],
            fields: isDate && change.value
              ? "userEnteredValue,userEnteredFormat.numberFormat"
              : "userEnteredValue",
          },
        };
      });
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ ...result, rowNumber: rowIndex + 1 });
    }

    if (action === "tardinessEmployeeLookup") {
      const empCode = requireEmployeeCode(body.empCode);
      const useMikaSheet = [
        "dashboard5",
        "manning",
        "masterlist",
      ].includes(
        normalizeHeader(assignment.category),
      );
      const lookupSheetLabel = useMikaSheet ? "MIKA" : "Consolidated";
      const lookupSheetAliases = useMikaSheet
        ? ["mika", "mikasheet"]
        : ["consolidated", "consolidatedsheet"];
      const lookupSheets = (metadata.sheets || []).filter((item) =>
        lookupSheetAliases.includes(normalizeHeader(item.properties?.title))
      );
      if (lookupSheets.length !== 1) {
        throw new HttpError(
          404,
          `Could not uniquely find the "${lookupSheetLabel}" tab in this assigned spreadsheet.`,
        );
      }
      const lookupSheetName = lookupSheets[0].properties?.title;
      if (!lookupSheetName) {
        throw new HttpError(
          500,
          `Could not read the ${lookupSheetLabel} sheet name.`,
        );
      }
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(lookupSheetName, useMikaSheet ? "A3:B" : "A1:ZZ10000")
        }`,
      );
      const values = Array.isArray(result.values)
        ? result.values as unknown[][]
        : [];
      if (useMikaSheet) {
        return jsonResponse(findMikaEmployee(values, empCode));
      }
      return jsonResponse(
        findEmployeeInLookupSheet(values, empCode, lookupSheetLabel),
      );
    }

    if (action === "attendanceCellUpdate") {
      let columnIndex = body.columnIndex;
      let value = body.value;
      const normalizedSheetName = normalizeHeader(sheetName);
      const isAttendanceRelieverSheet =
        normalizedSheetName === "attendancereliever";
      const isGroupedAttendanceSheet = isAttendanceRelieverSheet ||
        normalizedSheetName === "attendancecrosstraining";
      const attendanceFields = isAttendanceRelieverSheet
        ? attendanceRelieverFields
        : attendanceCrossTrainingFields;
      const sheetColumnCount = sheet.gridProperties?.columnCount;
      const attendanceColumnMaxIndex = isGroupedAttendanceSheet &&
          typeof sheetColumnCount === "number"
        ? Math.max(
          attendanceMaxColumnIndex,
          Math.min(sheetColumnCount - 1, googleSheetsMaxColumnIndex),
        )
        : attendanceMaxColumnIndex;
      const rowCount = sheet.gridProperties?.rowCount;
      if (
        typeof rowCount !== "number" || rowCount < 1
      ) {
        throw new HttpError(500, "Could not determine the attendance sheet row count.");
      }
      if (
        typeof columnIndex !== "number" || !Number.isInteger(columnIndex) ||
        columnIndex < 0 || columnIndex > attendanceColumnMaxIndex
      ) {
        throw new HttpError(400, "Choose a valid attendance column.");
      }

      const empCode = requireEmployeeCode(body.empCode);
      const attendanceDate = typeof body.attendanceDate === "string"
        ? body.attendanceDate
        : "";
      const headerResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(
            sheetName,
            `A1:${spreadsheetColumnName(attendanceColumnMaxIndex)}50`,
          )
        }`,
      );
      const headerValues = Array.isArray(headerResult.values)
        ? headerResult.values as unknown[][]
        : [];
      const attendanceHeader = findAttendanceHeader(headerValues);
      const headerRow = headerValues[attendanceHeader.rowNumber - 1] || [];
      const shiftColumnIndexes = headerRow
        .map((header, index) =>
          normalizeHeader(header) === "shift" ? index : -1
        )
        .filter((index) => index >= 0);
      const isShiftColumn = shiftColumnIndexes.length === 1 &&
        shiftColumnIndexes[0] === columnIndex;
      const attendanceField = typeof body.field === "string"
        ? normalizeHeader(body.field)
        : isShiftColumn
        ? "shift"
        : "astat";
      const fieldConfig = attendanceFields.find(({ field }) =>
        field === attendanceField
      );
      const subheaderRow = headerValues[attendanceHeader.rowNumber] || [];
      const requestedDateSerial = attendanceDate
        ? masterlistDateSerial(attendanceDate)
        : null;
      if (
        fieldConfig &&
        isGroupedAttendanceSheet &&
        requestedDateSerial !== null
      ) {
        for (
          let dateStartIndex = 23;
          dateStartIndex <= Math.min(
            attendanceColumnMaxIndex - 2,
            headerRow.length - 1,
            subheaderRow.length - 3,
          );
          dateStartIndex += 1
        ) {
          if (
            attendanceHeaderDateSerial(headerRow[dateStartIndex]) ===
              requestedDateSerial &&
            normalizeHeader(subheaderRow[
              dateStartIndex + fieldConfig.offset
            ]) === normalizeHeader(fieldConfig.label)
          ) {
            columnIndex = dateStartIndex + fieldConfig.offset;
            break;
          }
        }
      }
      const groupStartColumnIndex = fieldConfig
        ? columnIndex - fieldConfig.offset
        : -1;
      const hasDateHeader = groupStartColumnIndex >=
        (isGroupedAttendanceSheet ? 23 : 5) &&
        groupStartColumnIndex + 2 <= attendanceColumnMaxIndex &&
        hasDateValue(headerRow[groupStartColumnIndex]);
      const hasMatchingSubheader = Boolean(fieldConfig) &&
        normalizeHeader(subheaderRow[columnIndex]) ===
          normalizeHeader(fieldConfig?.label);
      const isStructuredDateColumn = hasDateHeader && hasMatchingSubheader;
      const hasStructuredHeaderTemplate =
        isGroupedAttendanceSheet &&
        headerRow.some((header, index) =>
          index >= 23 &&
          index + 2 <= attendanceColumnMaxIndex &&
          hasDateValue(header) &&
          attendanceFields.every(({ label, offset }) =>
            normalizeHeader(subheaderRow[index + offset]) ===
              normalizeHeader(label)
          )
        );
      let hasAttendanceSubheaderRow = hasStructuredHeaderTemplate;
      if (
        !hasAttendanceSubheaderRow &&
        isGroupedAttendanceSheet
      ) {
        for (
          let index = 23;
          index <= Math.min(
            attendanceColumnMaxIndex - 2,
            subheaderRow.length - 3,
          );
          index += 1
        ) {
          if (
            attendanceFields.every(({ label, offset }) =>
              normalizeHeader(subheaderRow[index + offset]) ===
                normalizeHeader(label)
            )
          ) {
            hasAttendanceSubheaderRow = true;
            break;
          }
        }
      }
      const isLegacyDateColumn = attendanceField === "astat" &&
        columnIndex >= (isGroupedAttendanceSheet ? 23 : 5) &&
        columnIndex <= attendanceColumnMaxIndex &&
        hasDateValue(headerRow[columnIndex]);
      const isDateColumn = Boolean(fieldConfig) &&
        (isStructuredDateColumn || isLegacyDateColumn);
      const firstEmployeeRowNumber = attendanceHeader.rowNumber +
        (hasAttendanceSubheaderRow ? 2 : 1);
      const createDateHeader = !isShiftColumn && !isDateColumn &&
        Boolean(fieldConfig) &&
        groupStartColumnIndex >= 23 &&
        groupStartColumnIndex + 2 <= attendanceColumnMaxIndex &&
        !hasCellData(headerRow[groupStartColumnIndex]) &&
        Boolean(attendanceDate) &&
        isGroupedAttendanceSheet;
      const insertSubheaderRow = createDateHeader &&
        !hasAttendanceSubheaderRow;
      if (
        (attendanceField === "shift") !== isShiftColumn ||
        (!isShiftColumn && !isDateColumn && !createDateHeader)
      ) {
        throw new HttpError(
          400,
          "Only SHIFT and the date fields defined on this attendance sheet can be edited.",
        );
      }
      if (isDateColumn) {
        if (requestedDateSerial === null) {
          throw new HttpError(400, "A date is required for this attendance column.");
        }
        if (
          attendanceHeaderDateSerial(
            headerRow[isStructuredDateColumn
              ? groupStartColumnIndex
              : columnIndex],
          ) !==
            requestedDateSerial
        ) {
          throw new HttpError(
            409,
            "The selected date does not match this column. Refresh the table and try again.",
          );
        }
      }
      const attendanceDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const allowedCellValues = isShiftColumn
        ? getActiveDropdownValues(
          "shift",
          ["AM", "PM"],
          attendanceDropdownOptions,
        )
        : attendanceField === "astat"
        ? getActiveDropdownValues(
          "attendancecategory",
          attendanceCellCategories,
          attendanceDropdownOptions,
        )
        : [];
      if (typeof value === "string") {
        value = value.toUpperCase();
      }
      if (
        typeof value !== "string" ||
        value.length > 5000 ||
        (["shift", "astat"].includes(attendanceField) &&
          value !== "" && !allowedCellValues.includes(value))
      ) {
        throw new HttpError(
          400,
          isShiftColumn
            ? "Choose AM or PM for SHIFT."
            : attendanceField === "astat"
            ? "Choose a category from the attendance list."
            : "Enter a value no longer than 5,000 characters.",
        );
      }
      if (createDateHeader && !value) {
        throw new HttpError(
          400,
          "Enter a value before creating a new date group.",
        );
      }
      const newDateSerial = createDateHeader
        ? requestedDateSerial ?? masterlistDateSerial(attendanceDate)
        : 0;

      const lastRowNumber = Math.min(rowCount, 10000);
      if (firstEmployeeRowNumber > lastRowNumber) {
        throw new HttpError(404, "No employee rows were found in this attendance sheet.");
      }
      if (createDateHeader) {
        if (rowCount > 10000 || (insertSubheaderRow && rowCount >= 10000)) {
          throw new HttpError(
            400,
            "Cannot safely add a date column to a sheet with more than 10,000 rows.",
          );
        }
        const columnCount = sheet.gridProperties?.columnCount;
        if (
          typeof sheet.sheetId !== "number" ||
          typeof columnCount !== "number"
        ) {
          throw new HttpError(
            500,
            "Could not determine the attendance sheet dimensions.",
          );
        }
        const groupEndColumnIndex = groupStartColumnIndex + 2;
        if (
          headerRow.slice(groupStartColumnIndex, groupEndColumnIndex + 1)
            .some(hasCellData)
        ) {
          throw new HttpError(
            409,
            "Cannot create this date group because its header columns already contain data.",
          );
        }
        const conflictingSubheader = attendanceFields.some(
          ({ label, offset }) => {
            const existing = subheaderRow[groupStartColumnIndex + offset];
            return hasCellData(existing) &&
              normalizeHeader(existing) !== normalizeHeader(label);
          },
        );
        if (conflictingSubheader) {
          throw new HttpError(
            409,
            "Cannot create this date group because its subheader columns are in use.",
          );
        }
        const firstDataRowNumber = firstEmployeeRowNumber;
        const lastExistingColumnIndex = Math.min(
          groupEndColumnIndex,
          columnCount - 1,
        );
        if (
          groupStartColumnIndex < columnCount &&
          firstDataRowNumber <= lastRowNumber
        ) {
          const targetStartColumn = spreadsheetColumnName(
            groupStartColumnIndex,
          );
          const targetEndColumn = spreadsheetColumnName(
            lastExistingColumnIndex,
          );
          const targetColumnResult = await googleApi(
            `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
              sheetRange(
                sheetName,
                `${targetStartColumn}${firstDataRowNumber}:${targetEndColumn}${lastRowNumber}`,
              )
            }?valueRenderOption=FORMULA`,
          );
          const targetColumnValues = Array.isArray(targetColumnResult.values)
            ? targetColumnResult.values as unknown[][]
            : [];
          if (
            targetColumnValues.some((row) =>
              Array.isArray(row) && row.some(hasCellData)
            )
          ) {
            throw new HttpError(
              409,
              "Cannot create this date group because its employee cells already contain data.",
            );
          }
        }
      }
      const empCodeColumn = spreadsheetColumnName(
        attendanceHeader.empCodeColumnIndex,
      );
      const employeeCodesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(
            sheetName,
            `${empCodeColumn}${firstEmployeeRowNumber}:${empCodeColumn}${lastRowNumber}`,
          )
        }`,
      );
      const employeeCodeRows = Array.isArray(employeeCodesResult.values)
        ? employeeCodesResult.values as unknown[][]
        : [];
      const normalizedEmpCode = empCode.toUpperCase();
      const matchingRowNumbers = employeeCodeRows.flatMap((row, index) => {
        const code = String(Array.isArray(row) ? row[0] ?? "" : "")
          .trim()
          .toUpperCase();
        return code === normalizedEmpCode
          ? [firstEmployeeRowNumber + index]
          : [];
      });
      if (!matchingRowNumbers.length) {
        throw new HttpError(404, `No employee was found with EMPCODE "${empCode}".`);
      }
      if (matchingRowNumbers.length > 1) {
        throw new HttpError(
          409,
          `EMPCODE "${empCode}" is not unique. Correct the duplicate codes before editing.`,
        );
      }
      const rowNumber = matchingRowNumbers[0] +
        (insertSubheaderRow ? 1 : 0);
      const cellData = value
        ? { userEnteredValue: { stringValue: value } }
        : {};
      const requests: Record<string, unknown>[] = [];
      if (createDateHeader) {
        const columnCount = sheet.gridProperties?.columnCount;
        if (
          typeof sheet.sheetId !== "number" ||
          typeof columnCount !== "number"
        ) {
          throw new HttpError(
            500,
            "Could not determine the attendance sheet dimensions.",
          );
        }
        if (insertSubheaderRow) {
          requests.push({
            insertDimension: {
              range: {
                sheetId: sheet.sheetId,
                dimension: "ROWS",
                startIndex: attendanceHeader.rowNumber,
                endIndex: attendanceHeader.rowNumber + 1,
              },
              inheritFromBefore: true,
            },
          });
        }
        const groupEndColumnIndex = groupStartColumnIndex + 2;
        if (columnCount < groupEndColumnIndex + 1) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "COLUMNS",
              length: groupEndColumnIndex + 1 - columnCount,
            },
          });
        }
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: attendanceHeader.rowNumber - 1,
              endRowIndex: attendanceHeader.rowNumber,
              startColumnIndex: groupStartColumnIndex,
              endColumnIndex: groupEndColumnIndex + 1,
            },
            rows: [{
              values: [
                {
                  userEnteredValue: { numberValue: newDateSerial },
                  userEnteredFormat: {
                    numberFormat: {
                      type: "DATE",
                      pattern: dashboardDateNumberFormat,
                    },
                  },
                },
                {},
                {},
              ],
            }],
            fields: "userEnteredValue,userEnteredFormat.numberFormat",
          },
        });
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: attendanceHeader.rowNumber,
              endRowIndex: attendanceHeader.rowNumber + 1,
              startColumnIndex: groupStartColumnIndex,
              endColumnIndex: groupEndColumnIndex + 1,
            },
            rows: [{
              values: attendanceFields.map(({ label }) => ({
                userEnteredValue: { stringValue: label },
              })),
            }],
            fields: "userEnteredValue",
          },
        });
      }
      requests.push({
        updateCells: {
          range: {
            sheetId: sheet.sheetId,
            startRowIndex: rowNumber - 1,
            endRowIndex: rowNumber,
            startColumnIndex: columnIndex,
            endColumnIndex: columnIndex + 1,
          },
          rows: [{ values: [cellData] }],
          fields: "userEnteredValue",
        },
      });
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({
        updated: true,
        rowNumber,
        createdDateHeader: createDateHeader,
        dateStartColumnIndex: createDateHeader
          ? groupStartColumnIndex
          : undefined,
      });
    }

    if (action === "tardinessRowUpdate") {
      const rowNumber = body.rowNumber;
      if (
        typeof rowNumber !== "number" || !Number.isInteger(rowNumber) ||
        rowNumber < 1
      ) {
        throw new HttpError(400, "Choose a valid monitoring data row.");
      }
      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const changes = parseChanges(
        body.changes,
        tardinessEditableFields,
        dashboardDropdownOptions.options,
        dashboardDropdownOptions.hiddenOptions,
      );
      const rowCount = sheet.gridProperties?.rowCount;
      if (typeof rowCount !== "number" || rowCount < 1) {
        throw new HttpError(500, "Could not determine the monitoring sheet row count.");
      }
      if (rowNumber > rowCount) {
        throw new HttpError(400, "Choose a valid monitoring data row.");
      }
      const valuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(sheetName, "A1:ZZ10000")
        }`,
      );
      const values = Array.isArray(valuesResult.values)
        ? valuesResult.values as unknown[][]
        : [];
      const tardinessTable = findTardinessHeader(values);
      if (
        rowNumber <= tardinessTable.headerRowNumber ||
        rowNumber > values.length
      ) {
        throw new HttpError(400, "Choose a valid monitoring data row.");
      }
      const empCode = requireEmployeeCode(body.empCode);
      const targetRow = values[rowNumber - 1] || [];
      const currentEmpCode = String(
        targetRow[tardinessTable.columnIndexes.empcode] ?? "",
      ).trim().toUpperCase();
      if (currentEmpCode !== empCode) {
        throw new HttpError(
          409,
          "This monitoring row no longer matches the selected EMPCODE. Refresh the table and try again.",
        );
      }
      const changesByField = new Map(
        changes.map(({ field, value }) => [field, value]),
      );
      const label = changesByField.get("label") ??
        String(targetRow[tardinessTable.columnIndexes.label] ?? "").toUpperCase();
      const lateRange = getTardinessLateRange(label);
      if (
        changes.length === 0 &&
        String(targetRow[tardinessTable.columnIndexes.laterange] ?? "")
          .trim().toUpperCase() === lateRange
      ) {
        return jsonResponse({ unchanged: true, lateRange });
      }
      const updates = [
        ...changes,
        { field: "laterange", value: lateRange },
      ];
      const requests = updates.map(({ field, value }) => ({
        updateCells: {
          range: {
            sheetId: sheet.sheetId,
            startRowIndex: rowNumber - 1,
            endRowIndex: rowNumber,
            startColumnIndex: tardinessTable.columnIndexes[field],
            endColumnIndex: tardinessTable.columnIndexes[field] + 1,
          },
          rows: [{
            values: [value
              ? { userEnteredValue: { stringValue: value } }
              : {}],
          }],
          fields: "userEnteredValue",
        },
      }));
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ updated: true, rowNumber, lateRange });
    }

    if (action === "idrRowAppend") {
      if (normalizeHeader(sheetName) !== "idr") {
        throw new HttpError(
          403,
          "IDR entries can only be added to the IDR sheet.",
        );
      }
      const changes = parseChanges(body.changes, idrEntryFields);
      const changesByField = new Map(
        changes.map(({ field, value }) => [field, value]),
      );
      const missingFields = [
        ["emploc", "EMPLOC"],
        ["fullname", "FULL NAME"],
        ["area", "AREA"],
        ["position", "POSITION"],
        ["offensedate", "OFFENSE/INCIDENT DATE"],
        ["noofinfractioncommitted", "NO. OF INFRACTION COMMITTED"],
        ["articleviolation", "ARTICLE VIOLATION"],
        ["infractions", "INFRACTIONS"],
        ["casedetail", "CASE DETAIL"],
        ["casesubdetail", "CASE SUB DETAIL"],
        ["disciplinaryaction", "DISCIPLINARY ACTION"],
        ["datenoticeexplainissued", "DATE NOTICE TO EXPLAIN (NTE) ISSUED"],
        ["dateofnoticedecision", "DATE OF NOTICE OF DECISION"],
        [
          "sectionheadapproveddateofsuspension",
          "SECTION HEAD APPROVED DATE OF SUSPENSION",
        ],
        ["status", "STATUS"],
        ["remarks", "REMARKS"],
      ]
        .filter(([field]) => !changesByField.get(field)?.trim())
        .map(([, label]) => label);
      if (missingFields.length) {
        throw new HttpError(
          400,
          `Complete the required fields: ${missingFields.join(", ")}.`,
        );
      }

      const dateFields = [
        "offensedate",
        "datenoticeexplainissued",
        "dateofnoticedecision",
        "sectionheadapproveddateofsuspension",
      ];
      const dateSerials = new Map<string, number>();
      dateFields.forEach((field) => {
        const value = changesByField.get(field) || "";
        if (value) {
          dateSerials.set(
            field,
            googleDateSerial(value, `Enter a valid ${field} date.`),
          );
        }
      });
      const valuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(sheetName, "A1:ZZ10000")
        }`,
      );
      const values = Array.isArray(valuesResult.values)
        ? valuesResult.values as unknown[][]
        : [];
      const idrTable = findIdrHeader(values);
      if (idrTable.headerRowNumber > 8) {
        throw new HttpError(
          400,
          "The IDR header must be within rows 1–8 so new entries can begin at row 10.",
        );
      }
      const rowIndex = Math.max(values.length, idrTable.headerRowNumber + 1, 9);
      if (rowIndex >= 10000) {
        throw new HttpError(
          400,
          "The IDR sheet has reached the 10,000-row entry limit.",
        );
      }
      const rowCount = sheet.gridProperties?.rowCount;
      if (typeof rowCount !== "number" || rowCount < 1) {
        throw new HttpError(500, "Could not determine the IDR sheet row count.");
      }
      const offenseDate = changesByField.get("offensedate") || "";
      const month = tardinessMonthNames[Number(offenseDate.slice(5, 7)) - 1];
      const updates = [
        ...changes.filter(({ field }) => field !== "month"),
        { field: "month", value: month },
      ];
      const requests: Record<string, unknown>[] = [];
      if (rowIndex >= rowCount) {
        requests.push({
          appendDimension: {
            sheetId: sheet.sheetId,
            dimension: "ROWS",
            length: rowIndex - rowCount + 1,
          },
        });
      }
      for (const { field, value } of updates) {
        const isDateField = dateFields.includes(field);
        const dateSerial = dateSerials.get(field);
        const cellData = isDateField && dateSerial !== undefined
          ? {
            userEnteredValue: { numberValue: dateSerial },
            userEnteredFormat: {
              numberFormat: {
                type: "DATE",
                pattern: dashboardDateNumberFormat,
              },
            },
          }
          : value
          ? { userEnteredValue: { stringValue: value } }
          : {};
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: idrTable.columnIndexes[field],
              endColumnIndex: idrTable.columnIndexes[field] + 1,
            },
            rows: [{ values: [cellData] }],
            fields: isDateField
              ? "userEnteredValue,userEnteredFormat.numberFormat"
              : "userEnteredValue",
          },
        });
      }
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ added: true, rowNumber: rowIndex + 1 });
    }

    if (action === "tardinessRowAppend" || action === "absentRowAppend") {
      const isAbsentEntry = action === "absentRowAppend";
      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const changes = parseChanges(
        body.changes,
        isAbsentEntry ? absentEntryFields : tardinessEntryFields,
        dashboardDropdownOptions.options,
        dashboardDropdownOptions.hiddenOptions,
      );
      const changesByField = new Map(
        changes.map(({ field, value }) => [field, value]),
      );
      const tardinessRequiredFields: Record<string, string> = {
        week: "WEEK",
        date: "DATE",
        empcode: "EMPCODE",
        fullname: "FULLNAME",
        sectionbldg: "SECTION BLDG",
        position: "POSITION",
        timein: "TIME IN",
        lateperminute: "LATE PER MINUTE",
        label: "LABEL",
        occurrence: "OCCURRENCE",
        transfertoidr: "TRANSFER TO IDR",
      };
      const absentRequiredFields: Record<string, string> = {
        week: "WEEK",
        date: "DATE",
        empcode: "EMPCODE",
        fullname: "FULL NAME",
        sectionbldg: "SECTION-BLDG",
        position: "POSITION",
        typeofleave: "TYPE OF LEAVE",
        withinformtocoordinator: "WITH INFORM TO COOR",
        withleaveform: "WITH LEAVE FORM",
        transfertoidr: "TRANSFER TO IDR",
      };
      const requiredFields = isAbsentEntry
        ? absentRequiredFields
        : tardinessRequiredFields;
      const missingFields = Object.entries(requiredFields)
        .filter(([field]) => !changesByField.get(field)?.trim())
        .map(([, label]) => label);
      if (missingFields.length) {
        throw new HttpError(
          400,
          `Complete the required fields: ${missingFields.join(", ")}.`,
        );
      }

      const date = changesByField.get("date") || "";
      const dateSerial = googleDateSerial(date, "Enter a valid date.");
      const monthName = tardinessMonthNames[Number(date.slice(5, 7)) - 1];
      if (!monthName) throw new HttpError(400, "Enter a valid date.");
      requireEmployeeCode(changesByField.get("empcode"));

      const valuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(sheetName, "A1:ZZ10000")
        }`,
      );
      const values = Array.isArray(valuesResult.values)
        ? valuesResult.values as unknown[][]
        : [];
      const monitoringTable = findTardinessHeader(
        values,
        isAbsentEntry ? absentEntryColumnAliases : tardinessEntryColumnAliases,
      );
      const rowIndex = values.length;
      if (rowIndex < monitoringTable.headerRowNumber) {
        throw new HttpError(400, "Could not determine where to add the monitoring entry.");
      }
      if (rowIndex >= 10000) {
        throw new HttpError(
          400,
          "The monitoring sheet has reached the 10,000-row entry limit.",
        );
      }
      const rowCount = sheet.gridProperties?.rowCount;
      if (typeof rowCount !== "number" || rowCount < 1) {
        throw new HttpError(500, "Could not determine the monitoring sheet row count.");
      }
      const updates = isAbsentEntry
        ? [...changes, { field: "month", value: monthName }]
        : [
          ...changes,
          { field: "month", value: monthName },
          {
            field: "laterange",
            value: getTardinessLateRange(changesByField.get("label") || ""),
          },
        ];
      const requests: Record<string, unknown>[] = [];
      if (rowIndex >= rowCount) {
        requests.push({
          appendDimension: {
            sheetId: sheet.sheetId,
            dimension: "ROWS",
            length: rowIndex - rowCount + 1,
          },
        });
      }
      for (const { field, value } of updates) {
        const isDate = field === "date";
        const cellData = isDate
          ? {
            userEnteredValue: { numberValue: dateSerial },
            userEnteredFormat: {
              numberFormat: {
                type: "DATE",
                pattern: dashboardDateNumberFormat,
              },
            },
          }
          : value
          ? { userEnteredValue: { stringValue: value } }
          : {};
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: monitoringTable.columnIndexes[field],
              endColumnIndex: monitoringTable.columnIndexes[field] + 1,
            },
            rows: [{ values: [cellData] }],
            fields: isDate
              ? "userEnteredValue,userEnteredFormat.numberFormat"
              : "userEnteredValue",
          },
        });
      }
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ added: true, rowNumber: rowIndex + 1 });
    }

    if (
      action === "momCellUpdate" || action === "momAppend" ||
      action === "momAdvance"
    ) {
      const valuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(sheetName, "A1:Z10000")
        }`,
      );
      const values = Array.isArray(valuesResult.values)
        ? valuesResult.values as unknown[][]
        : [];
      const momTable = getMomTable(values);
      const rowCount = sheet.gridProperties?.rowCount;
      if (typeof rowCount !== "number" || rowCount < 1) {
        throw new HttpError(500, "Could not determine the M.O.M sheet row count.");
      }

      if (action === "momAdvance") {
        const currentMarkers = values.flatMap((row, index) =>
          index + 1 > momTable.headerRowNumber &&
            isMomCurrentMeetingMarkerRow(
              row || [],
              momTable.headerColumnIndexes,
            )
            ? [index + 1]
            : []
        );
        const currentMarkerRowNumber = currentMarkers[currentMarkers.length - 1];
        if (!currentMarkerRowNumber) {
          return jsonResponse({ advanced: false });
        }

        let currentDateWeek = "";
        let lastPopulatedRowNumber = currentMarkerRowNumber;
        values.slice(currentMarkerRowNumber).forEach((row, index) => {
          if (!row?.some((cell) => String(cell ?? "").trim())) return;
          lastPopulatedRowNumber = currentMarkerRowNumber + index + 1;
          if (!currentDateWeek) {
            currentDateWeek = String(
              row[momTable.headerColumnIndexes[0]] ?? "",
            ).trim();
          }
        });
        const currentDate = getMomDateKey(currentDateWeek);
        const today = typeof body.today === "string" ? body.today : "";
        googleDateSerial(
          today,
          "A valid current date is required to advance the M.O.M meeting.",
        );
        if (!currentDate || currentDate >= today) {
          return jsonResponse({ advanced: false });
        }

        const nextMarkerRowNumber = lastPopulatedRowNumber + 1;
        const requests: Record<string, unknown>[] = [];
        if (nextMarkerRowNumber > rowCount) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "ROWS",
              length: nextMarkerRowNumber - rowCount,
            },
          });
        }
        const dateWeekColumnIndex = momTable.headerColumnIndexes[0];
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: nextMarkerRowNumber - 1,
              endRowIndex: nextMarkerRowNumber,
              startColumnIndex: dateWeekColumnIndex,
              endColumnIndex: dateWeekColumnIndex + 1,
            },
            rows: [{ values: [{ userEnteredValue: { stringValue: " " } }] }],
            fields: "userEnteredValue",
          },
        });
        await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({ requests }),
          },
        );
        return jsonResponse({
          advanced: true,
          archivedDate: currentDate,
          currentMeetingStartRowNumber: nextMarkerRowNumber,
        });
      }

      if (action === "momCellUpdate") {
        const dashboardDropdownOptions = await getDashboardDropdownOptions(
          normalizeHeader(assignment.category),
          spreadsheetId,
        );
        const rowNumber = body.rowNumber;
        const columnIndex = body.columnIndex;
        let value = body.value;
        if (
          typeof rowNumber !== "number" || !Number.isInteger(rowNumber) ||
          rowNumber <= momTable.headerRowNumber || rowNumber > values.length
        ) {
          throw new HttpError(400, "Choose a valid M.O.M data row.");
        }
        if (
          typeof columnIndex !== "number" || !Number.isInteger(columnIndex) ||
          !momTable.headerColumnIndexes.includes(columnIndex)
        ) {
          throw new HttpError(400, "Only the six approved M.O.M columns can be edited.");
        }
        if (typeof value !== "string" || value.length > 5000) {
          throw new HttpError(400, "M.O.M cell values must be text up to 5000 characters.");
        }
        const isImplementationDate =
          columnIndex === momTable.headerColumnIndexes[4];
        value = value.toUpperCase();
        if (isImplementationDate && value) {
          googleDateSerial(value, "Enter a valid DATE OF IMPLEMENTATION.");
        }
        const targetRow = values[rowNumber - 1] || [];
        if (isMomHeaderRow(targetRow, momTable.headerColumnIndexes)) {
          throw new HttpError(400, "M.O.M header rows cannot be edited.");
        }
        if (
          !momTable.headerColumnIndexes.some((index) =>
            String(targetRow[index] ?? "").trim()
          )
        ) {
          throw new HttpError(400, "Only existing M.O.M data rows can be edited.");
        }
        if (columnIndex === momTable.headerColumnIndexes[0]) {
          const mergeQuery = new URLSearchParams({
            fields: "sheets(properties(sheetId),merges)",
          });
          const mergeMetadata = await googleApi(
            `spreadsheets/${encodeURIComponent(spreadsheetId)}?${mergeQuery}`,
          ) as SheetMetadata;
          const merges = mergeMetadata.sheets?.find((item) =>
            item.properties?.sheetId === sheet.sheetId
          )?.merges || [];
          const isMergedContinuation = merges.some((range) =>
            range.startRowIndex !== undefined &&
            range.endRowIndex !== undefined &&
            range.startColumnIndex !== undefined &&
            range.endColumnIndex !== undefined &&
            rowNumber - 1 >= range.startRowIndex &&
            rowNumber - 1 < range.endRowIndex &&
            columnIndex >= range.startColumnIndex &&
            columnIndex < range.endColumnIndex &&
            rowNumber - 1 !== range.startRowIndex
          );
          if (isMergedContinuation) {
            throw new HttpError(
              400,
              "Edit DATE/WEEK in the first row of the merged meeting.",
            );
          }
        }
        const statusColumnIndex = momTable.headerColumnIndexes[5];
        if (columnIndex === statusColumnIndex && value) {
          const status = getActiveDropdownValues(
            "statusremarks",
            momStatusOptions,
            dashboardDropdownOptions,
          ).find((option) => option === value);
          if (!status) {
            throw new HttpError(400, "Choose Pending, Ongoing, or Done for STATUS REMARKS.");
          }
          value = status;
        }
        const cellData = isImplementationDate && value
          ? {
            userEnteredValue: {
              numberValue: googleDateSerial(
                value,
                "Enter a valid DATE OF IMPLEMENTATION.",
              ),
            },
            userEnteredFormat: {
              numberFormat: {
                type: "DATE",
                pattern: dashboardDateNumberFormat,
              },
            },
          }
          : { userEnteredValue: { stringValue: value } };
        await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({
              requests: [{
                updateCells: {
                  range: {
                    sheetId: sheet.sheetId,
                    startRowIndex: rowNumber - 1,
                    endRowIndex: rowNumber,
                    startColumnIndex: columnIndex,
                    endColumnIndex: columnIndex + 1,
                  },
                  rows: [{ values: [cellData] }],
                  fields: isImplementationDate && value
                    ? "userEnteredValue,userEnteredFormat.numberFormat"
                    : "userEnteredValue",
                },
              }],
            }),
          },
        );
        return jsonResponse({ updated: true, rowNumber, columnIndex });
      }

      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const rows = parseMomRows(
        body.rows,
        dashboardDropdownOptions.options.statusremarks || [],
        dashboardDropdownOptions.hiddenOptions.statusremarks || [],
      );
      const currentMarkers = values.flatMap((row, index) =>
        index + 1 > momTable.headerRowNumber &&
          isMomCurrentMeetingMarkerRow(
            row || [],
            momTable.headerColumnIndexes,
          )
          ? [index + 1]
          : []
      );
      const currentMarkerRowNumber = currentMarkers[currentMarkers.length - 1];
      const hasCurrentMarker = Boolean(currentMarkerRowNumber);
      if (!hasCurrentMarker && !rows[0].dateWeek.trim()) {
        throw new HttpError(400, "Enter DATE/WEEK in the first row before creating a current meeting.");
      }

      const markerRowNumber = currentMarkerRowNumber ?? values.length + 1;
      const firstDataRowNumber = hasCurrentMarker
        ? values.length + 1
        : markerRowNumber + 1;
      const existingCurrentRows = hasCurrentMarker
        ? values.slice(markerRowNumber)
        : [];
      const hasExistingCurrentRows = existingCurrentRows.some((row) =>
        row?.some((cell) => String(cell ?? "").trim())
      );
      const currentDateWeek = existingCurrentRows.map((row) =>
        String(row[momTable.headerColumnIndexes[0]] ?? "").trim()
      ).find(Boolean) || rows[0].dateWeek;
      if (!currentDateWeek.trim()) {
        throw new HttpError(400, "Enter DATE/WEEK in the first row before saving the current meeting.");
      }
      if (hasCurrentMarker) {
        const hasDifferentDateWeek = existingCurrentRows.some((row) => {
          const dateWeek = String(row[momTable.headerColumnIndexes[0]] ?? "")
            .trim();
          return dateWeek &&
            dateWeek.toUpperCase() !== currentDateWeek.trim().toUpperCase();
        });
        if (hasDifferentDateWeek) {
          throw new HttpError(
            409,
            "The current meeting contains more than one DATE/WEEK value and cannot be merged.",
          );
        }
      }
      if (
        rows.some(({ dateWeek }) =>
          dateWeek.trim() &&
          dateWeek.trim().toUpperCase() !== currentDateWeek.trim().toUpperCase()
        )
      ) {
        throw new HttpError(
          400,
          "All rows in a current meeting must use the same DATE/WEEK value.",
        );
      }
      const requiredEndRow = firstDataRowNumber + rows.length - 1;
      const requests: Record<string, unknown>[] = [];
      if (requiredEndRow > rowCount) {
        requests.push({
          appendDimension: {
            sheetId: sheet.sheetId,
            dimension: "ROWS",
            length: requiredEndRow - rowCount,
          },
        });
      }
      if (!hasCurrentMarker) {
        const dateWeekColumnIndex = momTable.headerColumnIndexes[0];
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: markerRowNumber - 1,
              endRowIndex: markerRowNumber,
              startColumnIndex: dateWeekColumnIndex,
              endColumnIndex: dateWeekColumnIndex + 1,
            },
            rows: [{ values: [{ userEnteredValue: { stringValue: " " } }] }],
            fields: "userEnteredValue",
          },
        });
      }
      rows.forEach((row, rowIndex) => {
        const rowNumber = firstDataRowNumber + rowIndex;
        const valuesForRow = momRowFields.map((field, fieldIndex) => ({
          columnIndex: momTable.headerColumnIndexes[fieldIndex],
          value: row[field as keyof MomRow],
        }));
        valuesForRow.forEach(({ columnIndex, value }) => {
          if (
            columnIndex === momTable.headerColumnIndexes[0] &&
            (hasExistingCurrentRows || rowIndex > 0)
          ) return;
          const isImplementationDate = fieldIndex === 4 && Boolean(value);
          const cellData = isImplementationDate
            ? {
              userEnteredValue: {
                numberValue: googleDateSerial(
                  value,
                  "Enter a valid DATE OF IMPLEMENTATION.",
                ),
              },
              userEnteredFormat: {
                numberFormat: {
                  type: "DATE",
                  pattern: dashboardDateNumberFormat,
                },
              },
            }
            : { userEnteredValue: { stringValue: value } };
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowNumber - 1,
                endRowIndex: rowNumber,
                startColumnIndex: columnIndex,
                endColumnIndex: columnIndex + 1,
              },
              rows: [{ values: [cellData] }],
              fields: isImplementationDate
                ? "userEnteredValue,userEnteredFormat.numberFormat"
                : "userEnteredValue",
            },
          });
        });
      });
      const firstCurrentRowNumber = markerRowNumber + 1;
      const currentRowsEndIndex = requiredEndRow;
      const mergeStartRowIndex = firstCurrentRowNumber - 1;
      if (currentRowsEndIndex - mergeStartRowIndex > 1) {
        const mergeQuery = new URLSearchParams({
          fields: "sheets(properties(sheetId),merges)",
        });
        const mergeMetadata = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}?${mergeQuery}`,
        ) as SheetMetadata;
        const merges = mergeMetadata.sheets?.find((item) =>
          item.properties?.sheetId === sheet.sheetId
        )?.merges || [];
        const dateWeekColumnIndex = momTable.headerColumnIndexes[0];
        const existingCurrentMerges = merges.filter((range) =>
          range.startRowIndex !== undefined &&
          range.endRowIndex !== undefined &&
          range.startColumnIndex !== undefined &&
          range.endColumnIndex !== undefined &&
          range.startRowIndex < currentRowsEndIndex &&
          range.endRowIndex > mergeStartRowIndex &&
          range.startColumnIndex <= dateWeekColumnIndex &&
          range.endColumnIndex > dateWeekColumnIndex
        );
        existingCurrentMerges.forEach((range) => {
          if (
            range.startColumnIndex !== dateWeekColumnIndex ||
            range.endColumnIndex !== dateWeekColumnIndex + 1 ||
            range.startRowIndex! < mergeStartRowIndex
          ) {
            throw new HttpError(
              409,
              "The current DATE/WEEK cells overlap a merge outside the current meeting.",
            );
          }
          requests.push({
            unmergeCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: range.startRowIndex,
                endRowIndex: range.endRowIndex,
                startColumnIndex: range.startColumnIndex,
                endColumnIndex: range.endColumnIndex,
              },
            },
          });
        });
        requests.push({
          mergeCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: mergeStartRowIndex,
              endRowIndex: currentRowsEndIndex,
              startColumnIndex: dateWeekColumnIndex,
              endColumnIndex: dateWeekColumnIndex + 1,
            },
            mergeType: "MERGE_ALL",
          },
        });
      }
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({
        appended: rows.length,
        currentMeetingStartRowNumber: markerRowNumber,
      });
    }

    if (action === "values") {
      const isSilMasterlist = normalizeHeader(assignment.category) === "sil" &&
        normalizeHeader(assignment.spreadsheet_name) ===
          "greatsolomonmasterlist2026" &&
        normalizeHeader(sheetName) === "masterlist2026";
      const isReportsSilMasterlist =
        normalizeHeader(assignment.category) === "others" &&
        normalizeHeader(assignment.spreadsheet_name) ===
          "greatsolomonmasterlist2026" &&
        normalizeHeader(sheetName) === "masterlist2026";
      const isReportsMasterlistTemplate =
        normalizeHeader(assignment.category) === "others" &&
        normalizeHeader(assignment.spreadsheet_name) ===
          "greatsolomonmasterlist2026" &&
        normalizeHeader(sheetName) === "masterlisttemplate";
      const isReportsSeparatedSheet =
        normalizeHeader(assignment.category) === "others" &&
        normalizeHeader(assignment.spreadsheet_name) ===
          "greatsolomonmasterlist2026" &&
        normalizeHeader(sheetName) === "separated";
      const isMasterlistTemplate =
        normalizeHeader(assignment.category) === "masterlist" &&
        normalizeHeader(sheetName) === "masterlisttemplate";
      const isAttendanceDashboard =
        normalizeHeader(assignment.category) === "attendance";
      let rangeSuffix = isSilMasterlist
        ? "A1:AG10000"
        : isReportsSilMasterlist || isReportsMasterlistTemplate ||
            isReportsSeparatedSheet ||
            isMasterlistTemplate
        ? "A1:AQ10000"
        : "A1:Z10000";
      if (isAttendanceDashboard) {
        const sheetColumnCount = sheet.gridProperties?.columnCount;
        const scanEndColumnIndex = typeof sheetColumnCount === "number"
          ? Math.min(sheetColumnCount - 1, googleSheetsMaxColumnIndex)
          : googleSheetsMaxColumnIndex;
        const headerRange = sheetRange(
          sheetName,
          `A1:${spreadsheetColumnName(scanEndColumnIndex)}50`,
        );
        const headerResult = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${headerRange}`,
        );
        const headerValues = Array.isArray(headerResult.values)
          ? headerResult.values as unknown[][]
          : [];
        let lastUsedColumnIndex = attendanceMaxColumnIndex;
        headerValues.forEach((row) => {
          if (!Array.isArray(row)) return;
          row.forEach((cell, index) => {
            if (hasCellData(cell)) {
              lastUsedColumnIndex = Math.max(lastUsedColumnIndex, index);
            }
          });
        });
        rangeSuffix =
          `A1:${spreadsheetColumnName(lastUsedColumnIndex)}10000`;
      }
      if (
        normalizeHeader(assignment.category) === "dashboard5" &&
        normalizeHeader(sheetName) === "idr"
      ) {
        const headerRange = sheetRange(sheetName, "A1:Z8");
        const dataRange = sheetRange(sheetName, "A10:Z10000");
        const rawQuery = new URLSearchParams({
          valueRenderOption: "UNFORMATTED_VALUE",
        });
        const [headerResult, dataResult, rawHeaderResult, rawDataResult] =
          await Promise.all([
            googleApi(
              `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${headerRange}`,
            ),
            googleApi(
              `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${dataRange}`,
            ),
            googleApi(
              `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${headerRange}?${rawQuery}`,
            ),
            googleApi(
              `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${dataRange}?${rawQuery}`,
            ),
          ]);
        const firstEightRows = (values: unknown): unknown[][] => {
          const rows = Array.isArray(values) ? values as unknown[][] : [];
          const prefix = rows.slice(0, 8);
          while (prefix.length < 8) prefix.push([]);
          return prefix;
        };
        const remainingRows = (values: unknown): unknown[][] =>
          Array.isArray(values) ? values as unknown[][] : [];
        return jsonResponse({
          values: [
            ...firstEightRows(headerResult.values),
            [],
            ...remainingRows(dataResult.values),
          ],
          rawValues: [
            ...firstEightRows(rawHeaderResult.values),
            [],
            ...remainingRows(rawDataResult.values),
          ],
        });
      }
      const range = sheetRange(sheetName, rangeSuffix);
      const masterlistTemplateName = normalizeHeader(assignment.category) === "masterlist"
        ? metadata.sheets?.find((item) =>
          normalizeHeader(item.properties?.title) === "masterlisttemplate"
        )?.properties?.title
        : undefined;
      const masterlistStatusPromise = masterlistTemplateName
        ? googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
            sheetRange(masterlistTemplateName, "AQ6:AQ")
          }`,
        ).then((result) => countMasterlistStatusValues(result.values))
        : Promise.resolve(null);
      const rawQuery = new URLSearchParams({
        valueRenderOption: "UNFORMATTED_VALUE",
      });
      const [result, rawResult, masterlistStatusResult] = await Promise.all([
        googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${range}`,
        ),
        googleApi(
          `spreadsheets/${
            encodeURIComponent(spreadsheetId)
          }/values/${range}?${rawQuery}`,
        ),
        masterlistStatusPromise,
      ]);
      return jsonResponse({
        ...result,
        rawValues: Array.isArray(rawResult.values) ? rawResult.values : [],
        masterlistStatusCounts: masterlistStatusResult,
      });
    }

    if (action === "append" || action === "update") {
      let changes = parseChanges(
        body.changes,
        action === "append" ? appendFields : updateFields,
      );
      if (action === "append" && !changes.some((change) => change.field === "empcode")) {
        throw new HttpError(400, "EMPCODE is required when adding an employee.");
      }
      const needsOptions = changes.some((change) =>
        (change.field === "areaassignmentsection" ||
          change.field === "position") && change.value
      );
      const options = needsOptions
        ? await getDropdownOptions(
          assignment.spreadsheet_name || assignment.spreadsheet_id,
        )
        : { areaAssignments: [], positions: [] };
      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      changes = validateChanges(
        changes,
        options,
        dashboardDropdownOptions.options,
        dashboardDropdownOptions.hiddenOptions,
      );
      const table = await getEmployeeTable(spreadsheetId, sheetName);
      const columnChanges = changes.map((change) => ({
        ...change,
        columnIndex: headerColumnIndex(table, change.field),
      }));

      if (action === "append") {
        const empCode = requireEmployeeCode(
          changes.find((change) => change.field === "empcode")?.value,
        );
        if (matchingEmployeeRows(table, empCode).length) {
          throw new HttpError(409, "That EMPCODE is already in use.");
        }
        const rowCount = sheet.gridProperties?.rowCount;
        if (typeof rowCount !== "number") {
          throw new HttpError(500, "Could not determine the MANNING tab row count.");
        }
        const rowIndex = table.values.length;
        const requests: Record<string, unknown>[] = [];
        if (rowIndex >= rowCount) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "ROWS",
              length: rowIndex - rowCount + 1,
            },
          });
        }
        for (const change of columnChanges) {
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: change.columnIndex,
                endColumnIndex: change.columnIndex + 1,
              },
              rows: [{ values: [googleCellData(change)] }],
              fields: googleCellFields(change),
            },
          });
        }
        const result = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({ requests }),
          },
        );
        return jsonResponse(result);
      }

      const empCode = requireEmployeeCode(body.empCode);
      const rowIndex = uniqueEmployeeRow(table, empCode);
      const newEmpCode = changes.find((change) => change.field === "empcode")
        ?.value;
      if (
        newEmpCode &&
        matchingEmployeeRows(table, newEmpCode).some((match) => match !== rowIndex)
      ) {
        throw new HttpError(409, "That EMPCODE is already in use.");
      }
      let updateResult: Record<string, unknown> = {};
      if (columnChanges.length) {
        const updateRequests: Record<string, unknown>[] = columnChanges.map((change) => ({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: change.columnIndex,
              endColumnIndex: change.columnIndex + 1,
            },
            rows: [{ values: [googleCellData(change)] }],
            fields: googleCellFields(change),
          },
        }));
        updateResult = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          { method: "POST", body: JSON.stringify({ requests: updateRequests }) },
        );
      }

      let evaluatedTable = table;
      if (columnChanges.length) {
        try {
          evaluatedTable = await getEmployeeTable(spreadsheetId, sheetName);
        } catch (error) {
          const message = error instanceof Error ? error.message : String(error);
          throw new HttpError(
            502,
            `Row updated, but formula results could not be checked. It remains in MANNING. ${message}`,
          );
        }
      }
      let transferState: {
        table: EmployeeTable;
        rowIndex: number;
        requirements: string[];
      };
      try {
        transferState = await waitForFormulaTransferValues(
          spreadsheetId,
          sheetName,
          empCode,
          evaluatedTable,
          columnChanges.length > 0,
        );
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new HttpError(
          502,
          `Row updated, but formula results could not be checked. It remains in MANNING. ${message}`,
        );
      }
      evaluatedTable = transferState.table;
      const evaluatedRowIndex = transferState.rowIndex;
      const transferRequirements = transferState.requirements;
      const shouldTransfer = transferRequirements.length === 0;
      if (!shouldTransfer) {
        return jsonResponse({
          ...updateResult,
          unchanged: columnChanges.length === 0,
          transferred: false,
          transferRequirements,
        });
      }

      const requests: Record<string, unknown>[] = [];
      const inactiveSheets = (metadata.sheets || []).filter((item) =>
        normalizeHeader(item.properties?.title) === "inactive"
      );
      if (inactiveSheets.length !== 1) {
        throw new HttpError(
          400,
          "Could not uniquely find the INACTIVE sheet. The row was updated and remains in MANNING.",
        );
      }
      const inactiveSheetName = inactiveSheets[0].properties?.title;
      if (!inactiveSheetName) {
        throw new HttpError(
          400,
          "The INACTIVE sheet is missing its tab name. The row was updated and remains in MANNING.",
        );
      }
      const inactiveSheet = findSheet(metadata, inactiveSheetName);
      const inactiveTable = await getEmployeeTable(
        spreadsheetId,
        inactiveSheetName,
      );
      const destinationRows = matchingEmployeeRows(inactiveTable, empCode);
      if (destinationRows.length > 1) {
        throw new HttpError(
          409,
          `EMPCODE ${empCode} appears more than once in INACTIVE. The row was updated and remains in MANNING.`,
        );
      }
      const mappings = transferColumnMappings(
        evaluatedTable.headers,
        inactiveTable.headers,
      );
      if (
        !mappings.some(({ sourceIndex, destinationIndex }) =>
          sourceIndex === evaluatedTable.empCodeColumnIndex &&
          normalizeHeader(inactiveTable.headers[destinationIndex]) === "empcode"
        )
      ) {
        throw new HttpError(
          400,
          "Could not safely match EMPCODE between MANNING and INACTIVE. The row was updated and remains in MANNING.",
        );
      }
      const destinationRowIndex = destinationRows[0] ??
        nextAvailableRowIndex(inactiveTable);
      const inactiveRowCount = inactiveSheet.gridProperties?.rowCount;
      if (typeof inactiveRowCount !== "number") {
        throw new HttpError(
          500,
          "Could not determine the INACTIVE sheet row count. The row was updated and remains in MANNING.",
        );
      }
      if (!destinationRows.length && destinationRowIndex >= inactiveRowCount) {
        requests.push({
          appendDimension: {
            sheetId: inactiveSheet.sheetId,
            dimension: "ROWS",
            length: destinationRowIndex - inactiveRowCount + 1,
          },
        });
      }
      mappings.forEach(({ sourceIndex, destinationIndex }) => {
        requests.push({
          copyPaste: {
            source: {
              sheetId: sheet.sheetId,
              startRowIndex: evaluatedRowIndex,
              endRowIndex: evaluatedRowIndex + 1,
              startColumnIndex: sourceIndex,
              endColumnIndex: sourceIndex + 1,
            },
            destination: {
              sheetId: inactiveSheet.sheetId,
              startRowIndex: destinationRowIndex,
              endRowIndex: destinationRowIndex + 1,
              startColumnIndex: destinationIndex,
              endColumnIndex: destinationIndex + 1,
            },
            pasteType: "PASTE_NORMAL",
            pasteOrientation: "NORMAL",
          },
        });
      });
      try {
        await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          { method: "POST", body: JSON.stringify({ requests }) },
        );
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        if (/protected/i.test(message)) {
          throw new HttpError(
            403,
            `Row updated, but transfer was blocked because the INACTIVE destination cells are protected. The row remains in MANNING. Ask the spreadsheet owner to allow the configured service account to edit those cells or unprotect them. ${message}`,
          );
        }
        throw error;
      }
      let verifiedDestinationRows: number[] = [];
      try {
        for (const delay of [0, 250, 500, 750]) {
          if (delay) {
            await new Promise<void>((resolve) => setTimeout(resolve, delay));
          }
          const verifiedTable = await getEmployeeTable(
            spreadsheetId,
            inactiveSheetName,
          );
          verifiedDestinationRows = matchingEmployeeRows(
            verifiedTable,
            empCode,
          );
          if (verifiedDestinationRows.length > 1) {
            throw new HttpError(
              409,
              `EMPCODE ${empCode} appears more than once in INACTIVE after copying. The row remains in MANNING.`,
            );
          }
          if (verifiedDestinationRows.length === 1) break;
        }
      } catch (error) {
        if (error instanceof HttpError) throw error;
        const message = error instanceof Error ? error.message : String(error);
        throw new HttpError(
          502,
          `Could not verify the INACTIVE copy. The row remains in MANNING; check INACTIVE before retrying. ${message}`,
        );
      }
      if (verifiedDestinationRows.length !== 1) {
        throw new HttpError(
          502,
          "The row was not confirmed in INACTIVE after copying. It remains in MANNING; no source row was deleted.",
        );
      }
      const destinationRowNumber = verifiedDestinationRows[0] + 1;
      let sourceRowIndexToDelete: number;
      try {
        const sourceTable = await getEmployeeTable(spreadsheetId, sheetName);
        sourceRowIndexToDelete = uniqueEmployeeRow(sourceTable, empCode);
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new HttpError(
          502,
          `The row was copied to INACTIVE row ${destinationRowNumber}, but could not be safely located for removal from MANNING. It may now exist in both sheets. ${message}`,
        );
      }
      let deleteResult: Record<string, unknown>;
      try {
        deleteResult = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({
              requests: [{
                deleteDimension: {
                  range: {
                    sheetId: sheet.sheetId,
                    dimension: "ROWS",
                    startIndex: sourceRowIndexToDelete,
                    endIndex: sourceRowIndexToDelete + 1,
                  },
                },
              }],
            }),
          },
        );
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new HttpError(
          502,
          `The row was copied to INACTIVE row ${destinationRowNumber}, but could not be deleted from MANNING. It remains in both sheets. ${message}`,
        );
      }
      return jsonResponse({
        ...deleteResult,
        transferred: true,
        transferRequirements,
        destinationRow: destinationRowNumber,
      });
    }

    if (action === "delete") {
      const empCode = requireEmployeeCode(body.empCode);
      const table = await getEmployeeTable(spreadsheetId, sheetName);
      const rowIndex = uniqueEmployeeRow(table, empCode);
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
                  startIndex: rowIndex,
                  endIndex: rowIndex + 1,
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
