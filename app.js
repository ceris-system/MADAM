const STORAGE = {
  appRevision: "apps-dashboard-asset-revision"
};

const APP_UPDATE_ASSETS = [
  "./index.html",
  "./app.js?v=pwa-v235",
  "./styles.css?v=pwa-v119",
  "./login-background.svg",
  "./login.html",
  "./login.js?v=login-v2",
  "./admin.html",
  "./admin.js?v=admin-v14",
  "./supabase-config.js",
  "./supabase-client.js",
  "./auth-guard.js",
  "./disable-pwa.js",
  "./privacy.html",
  "./icons/mama-sita-192.png",
  "./icons/mama-sita-512.png"
];

const MIKA_XLSX_CDN_URL =
  "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
const MIKA_XLSX_INTEGRITY =
  "sha384-EnyY0/GSHQGSxSgMwaIPzSESbqoOLSexfnSMN2AP+39Ckmn92stwABZynq1JyzdT";
const MAX_MIKA_UPLOAD_FILE_BYTES = 10 * 1024 * 1024;
let mikaXlsxLibraryPromise = null;

const EMPLOYEE_SUMMARY_HEADERS = ["NO", "EMPCODE", "FULL NAME", "AREA ASSIGNMENT/SECTION", "POSITION"];
const DASHBOARD_MONTH_FORMATTER = new Intl.DateTimeFormat("en-US", {
  month: "long",
  timeZone: "UTC"
});
const DASHBOARD_MONTH_NAMES = [
  "january", "february", "march", "april", "may", "june",
  "july", "august", "september", "october", "november", "december"
];
const MOM_EDITABLE_HEADERS = [
  "DATE/WEEK",
  "CONCERN",
  "ACTION",
  "RESPONSIBLE",
  "DATE OF IMPLEMENTATION",
  "STATUS REMARKS"
];
const MOM_STATUS_OPTIONS = ["PENDING", "ONGOING", "DONE"];
const MASTERLIST_SUMMARY_COLUMNS = [
  { label: "NO", aliases: ["NO", "NUMBER", "SERIAL NO"] },
  { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
  { label: "FULL NAME", aliases: ["FULL NAME", "EMPLOYEE NAME", "NAME"] },
  { label: "AREA", aliases: ["AREA", "AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "SECTION"] },
  { label: "POSITION", aliases: ["POSITION"] },
  { label: "DATE HIRED", aliases: ["DATE HIRED", "DATE OF HIRE", "HIRING DATE"] },
  { label: "EMP STATUS", aliases: ["EMP STATUS", "EMPLOYEE STATUS", "EMPLOYMENT STATUS", "STATUS"] }
];
const MASTERLIST_READ_ONLY_EDIT_FIELDS = [
  "AGING",
  "TENURE",
  "MIKA STATUS",
  "G_TYPE",
  "AGE",
  "MONTH OF LAST DAY",
];
const MASTERLIST_NEW_ENTRY_FIELDS = [
  { label: "EMPCODE", aliases: ["empcode"] },
  { label: "FULL NAME", aliases: ["fullname"] },
  { label: "CLIENT DEPLOYMENT", aliases: ["clientdeployment"] },
  { label: "PLANT/WAREHOUSE LOCATION", aliases: ["plantwarehouselocation"] },
  { label: "DEPARTMENT", aliases: ["department"] },
  { label: "AREA", aliases: ["area", "areaassignmentsection", "areaassignment", "section"] },
  { label: "POSITION", aliases: ["position"] },
  { label: "DATE OF INTERNAL ORIENTATION", aliases: ["dateofinternalorientation"] },
  { label: "DATE OF PRE-EMPLOYMENT ORIENTATION", aliases: ["dateofpreemploymentorientation"] },
  { label: "DATE HIRED", aliases: ["datehired", "dateofhire", "hiringdate"] },
  { label: "EMP STATUS", aliases: ["empstatus", "employeestatus", "employmentstatus", "status"] },
];
const MASTERLIST_EMP_STATUS_OPTIONS = [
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
];
const LEAVE_MONITORING_STATUS_OPTIONS = [
  "APPROVED",
  "PENDING",
  "DISAPPROVED",
  "CANCELLED",
];
const LEAVE_TYPE_OPTIONS = [
  "Vacation Leave (VL)",
  "Sick Leave (SL)",
  "Paternity Leave (PL)",
  "Emergency Leave (EL)",
  "Funeral Leave (FL)",
  "Maternity Leave (ML)",
  "Other Leave (OL)",
];
const LEAVE_APPROVER_OPTIONS = [
  "Ms. Janette",
  "Mr. Jandel",
  "Ms. Tere",
  "Ms. Cecille",
];
const LEAVE_MONITORING_FIELDS = [
  { field: "empcode", label: "EMPCODE", type: "text", required: true },
  { field: "fullname", label: "FULLNAME", type: "text", required: true, readOnly: true },
  { field: "leavetype", label: "LEAVE TYPE", type: "select", required: true },
  { field: "relieverby", label: "RELIEVER BY", type: "text" },
  {
    field: "ifotherleavepleasespecify",
    label: "IF OTHER LEAVE PLEASE SPECIFY",
    type: "textarea",
  },
  { field: "datefiled", label: "DATE FILED", type: "date", required: true },
  { field: "leavestart", label: "LEAVE START", type: "date", required: true },
  { field: "leaveend", label: "LEAVE END", type: "date", required: true },
  { field: "approvebyint", label: "APPROVE BY (INT)", type: "select" },
  { field: "status", label: "STATUS", type: "select", required: true },
  { field: "remarks", label: "REMARKS", type: "textarea" },
];
const MASTERLIST_EDIT_FIELDS = [
  ["DEPARTMENT"],
  ["AREA", "AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "SECTION"],
  ["POSITION"],
  ["DATE OF INTERNAL ORIENTATION"],
  ["DATE OF PRE-EMPLOYMENT ORIENTATION"],
  ["DATE HIRED", "DATE OF HIRE", "HIRING DATE"],
  ["EMP STATUS", "EMPLOYEE STATUS", "EMPLOYMENT STATUS", "STATUS"],
  ["DATE OF INTERNAL REFRESHER (1ST) INCLUDE MMC TRAINING (OSH, BCR,GMP, BFS,WM,HM & ALLERGEN)"],
  ["DATE OF INTERNAL REFRESHER (2ND) INCLUDE MMC TRAINING"],
  ["DATE OF MMC REFRESHER (1ST)"],
  ["DATE OF MMC REFRESHER (2ND)"],
  ["MONTH OF HIRED"],
  ["D_REG"],
  ["CONTACT NUMBER"],
  ["D_BIRTH"],
  ["SEX"],
  ["CIVILSTAT"],
  ["COMPLETE ADDRESS"],
  ["MUNICIPALITY"],
  ["RATE"],
];
const MASTERLIST_INACTIVE_EDIT_FIELDS = [
  { label: "LAST DAY", aliases: ["lastday"] },
  { label: "REASON", aliases: ["reason"] },
  { label: "REASON DETAILED", aliases: ["reasondetailed"] },
  { label: "DOCUMENT STATUS", aliases: ["documentstatus"] },
  { label: "LACKING", aliases: ["lacking"] },
  { label: "CLEARANCE SUBMITTED DATE", aliases: ["clearancesubmitteddate"] },
  { label: "WITH HOLD LAST SALARY AMOUNT", aliases: ["withholdlastsalaryamount"] },
  { label: "CUT OFF HOLD", aliases: ["cutoffhold"] },
];
function uniqueMasterlistOptions(values) {
  const options = new Map();
  values.forEach((value) => {
    const option = value.trim().replace(/\s+/g, " ").toUpperCase();
    if (option && !options.has(option)) options.set(option, option);
  });
  return [...options.values()];
}

const MASTERLIST_AREA_OPTIONS = uniqueMasterlistOptions([
  "Transport",
  "WIP",
  "PM",
  "FG",
  "FLO SANDOVAL",
  "FLO",
  "FG SANDOVAL",
  "FLO MARIWASA",
  "COMPLIANCE",
  "COMPLIANCE - CROSS TRAINEE",
  "WASHING AREA",
  "PM - MARIWASA",
  "PM - SANDOVAL",
  "RAW MAT",
  "SALES & MARKETING",
  "PRE-WEIGHING",
  "RELIEVER",
  "Coordinator",
  "FLO - RELIEVER",
  "WIP - CROSS TRAINEE",
  "WIP - SEASONAL",
  "PM - CROSS TRAINEE",
  "COMPLIANCE - RELIEVER",
  "TRANSPORT",
  "SANDOVAL",
  "PRODUCTION",
  "BOZZAR 3 ",
  "FR1",
  "STE",
  "RM",
  "MANNUAL PACKAGING",
  "DRIVER REG",
  "HR COORDINATOR",
  "BOZZAR 2",
  "LOGISTIC",
  "BOZZAR 2 ",
  "COOR",
  "RELIEVER/  SANDOVAL",
  "TRAINEE",
  "COORDINATOR",
  "OFFICE",
  "FG-SANDOVAL",
  "FLO JENNYS",
]);
const MASTERLIST_POSITION_OPTIONS = uniqueMasterlistOptions([
  "HELPER",
  "MACHINE OPERATOR",
  "STOCKMAN",
  "STOCKMAN/CHECKER",
  "FORKLIFT OPERATOR",
  "SHIFT RECIEVER/ ORACLE ENCODER",
  "PICKER",
  "COMPLIANCE",
  "MACHINE OPERATOR",
  "CROSS TRAINEE - COMPLIANCE",
  "MACHINE LABELING",
  "LAY OUTING",
  "GALLON STICKERING",
  "10 WHEELER DRIVER",
  "UTILITY",
  "MIPS SYSTEM ENCODER",
  "SHIFT RECIEVER TL/ ORACLE ENCODER",
  "SHRINK WRAPPING M.O",
  "EMPLOYEES SELLING",
  "ONLINE SELLING",
  "RECEIVER",
  "PALLET & CONTAINER CLEANER",
  "ADMIN ENCODER",
  "TEAM LEADER LABEL SAUCES",
  "SHIFT TEAM LEADER",
  "TL - Forklift Operator",
  "HYBRID FORKLIFT OPS/LINE LEADER",
  "STICKERING TEAM LEADER",
  "TEAM LEADER MARIWASA",
  "TEAM LEADER SHRINK WRAPPE",
  "FORKLIFT OPERATOR RM",
  "FG QC",
  "UTILITY COLD STORAGED",
  "Inventory Asst./ADMIN",
  "TEAM LEADER STOCKMAN",
  "STICKERING SAUCES",
  "PILER",
  "Receiver/Assigned at Sandoval",
  "STICKERING MIXES TEAM LEADER",
  "STICKERING",
  "HAPA MACHINE OPERATOR",
  "TEAM LEADER",
  "SHIFT TEAM LEADER/ RECEIVER",
  "MIP ENCODER/ ONLINE SELLING",
  "PRINTING",
  "MANUAL LABELING",
  "MARKETING HELPER",
  "Q.C TAPING",
  "Runner/Encoder",
  "LIQUID PREP.",
  "RE Q.C",
  "SALES COORDINATOR",
  "GEN WORKER - RELIEVER",
  "REGULAR DRIVER",
  "ENCODER",
  "POS OPERATOR",
  "SHIPPING MARKS",
  "Coordinator",
  "General Worker",
  "RELIEVER/BUFFER - FORKLIFT OPTR",
  "ENCODER/STOCKMAN",
  "ISSUANCE",
  "Re-QC Stockman",
  "CROSS TRAINEE - RE-QC",
  "COORDINATOR",
  "STOCKMAN/RECEIVING ISSUANCE ASST.",
  "SHRINK WRAPPING",
  "WASHER",
  "CROSS TRAINEE - POS",
  "QC",
  " SEASONAL - STICKERING MIXES ",
  "CROSS TRAINEE - STOCKMAN",
  "LOCAL SALES COORDINATOR",
  "RECEIVER ENCODER",
  "Re-QC",
  "CROSS TRAINEE - STICKERING",
  "TL SAUCES",
  "RE QC",
  "MANUAL LABELLING",
  "RELIEVER",
  "HR COORDINATOR",
  "TAPER",
  "PRINTING LABEL",
  "QCC",
  "ROVING",
  "TRAINEE MACHINE OPERATOR",
  "Trainee Qc",
  "WASHING AREA",
  "ASST. MACHINE OPERATOR",
  "TRAINEE TAPER",
  "RM ENCODER",
  "TRAINEE STL",
  "TRANIEE QCC",
  "DRIVER 10W",
  "STL",
  "TRAINEE QCC",
  "PRINTING   ",
  "LIQUID PREPARATION",
  "STICKERING MIXES",
  " TRAINEE SHIFT TEAM LEADER",
  "GALLONS",
  "STOCKMAN/FLO",
  "STOCKMAN COLLATERAL",
  "POS PRINTING",
  "TL",
  "POS",
  "LOGISTIC CREW",
  "POS Printing",
  "Forklift Operator",
  "Forklift Operator LL",
  "OUTPUT ENCODER",
  "FORLIFT OPS",
  "MACHINE PRINTING",
  "Stickering Sauces",
  "Stockman",
  "Q.C PRINTING",
  "TL/ADMIN",
  "Gen Worker",
  "Stickering Mixes",
  "PRINTING MACHINE Q.C",
  "COLD STORAGE UTILITY",
  "Stockman Team Leader",
  "ADMIN",
  "COLD STORAGE STOCKMAN",
  "FORKLIFT OPERATOR - BUFFER",
  "MACHINE PRINTING Q.C",
  "Labeling Line Leader",
  "PALLET CONTAINER CLEANER",
  "RELIEVER - ENCODER",
  "Machine Printing Operator",
  "ASST. ISSUANCE",
  "INVENTORY/STOCKMAN",
  "HELPER LOADING AREA",
  "TL STICKERING SAUCES",
  "RECEIVING ISSUANCE ASST.",
]);
const SIL_SPREADSHEET_NAME = "GREAT SOLOMON_MASTERLIST_2026";
const SIL_SHEET_NAME = "MASTERLIST 2026*";
const MEMBER_REPORT_SPREADSHEET_NAME = "GREAT SOLOMON_MASTERLIST_2026";
const MASTERLIST_STATUS_COLUMN_INDEX = 42;
const REPORT_DATE_COLUMN_START_INDEX = 6;
const REPORT_DATE_COLUMN_END_INDEX = 377;
const MEMBER_REPORT_SEPARATED_SHEET_NAME = "SEPARATED*";
const ATTENDANCE_MAX_COLUMN_INDEX = 701;
const ATTENDANCE_DATE_COLUMN_START_INDEX = 23;
const ATTENDANCE_MASTERLIST_COLUMNS = [
  { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
  { label: "FULL NAME", aliases: ["FULL NAME", "EMPLOYEE NAME", "NAME"] },
  { label: "POSITION", aliases: ["POSITION"] },
  { label: "AREA", aliases: ["AREA", "AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "SECTION"] },
  { label: "SHIFT", aliases: ["SHIFT"] }
];
const ATTENDANCE_CROSS_TRAINING_FIELDS = [
  { field: "astat", label: "A.STAT", offset: 0 },
  { field: "areaofcrosstrain", label: "AREA OF CROSS TRAIN", offset: 1 },
  { field: "remarks", label: "REMARKS", offset: 2 },
];
const ATTENDANCE_RELIEVER_FIELDS = [
  { field: "astat", label: "A.STAT", offset: 0 },
  { field: "areaofreliever", label: "AREA OF RELIEVER", offset: 1 },
  { field: "nameofreliever", label: "NAME OF RELIEVER", offset: 2 },
];
const TARDINESS_SUMMARY_COLUMNS = [
  { label: "MONTH", aliases: ["MONTH"] },
  { label: "WEEK", aliases: ["WEEK"] },
  { label: "DATE", aliases: ["DATE"] },
  { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
  { label: "FULL NAME", aliases: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"] },
  { label: "SECTION-BLDG", aliases: ["SECTION BLDG", "SECTION/BLDG", "SECTION-BLDG"] },
  { label: "POSITION", aliases: ["POSITION"] }
];
const IDR_TABLE_COLUMNS = [
  { label: "NO", aliases: ["NO", "NUMBER", "SERIAL NO"] },
  {
    label: "EMPLOC",
    aliases: [
      "EMPLOC",
      "EMP LOC",
      "EMPLOYEE LOCATION",
      "EMPCODE",
      "EMP CODE",
      "EMPLOYEE CODE",
    ],
  },
  {
    label: "FULL NAME",
    aliases: ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
  },
  {
    label: "AREA",
    aliases: [
      "AREA",
      "AREA ASSIGNMENT",
      "AREA ASSIGNMENT/SECTION",
      "SECTION",
      "SECTION-BLDG",
      "SECTION/BLDG",
    ],
  },
  { label: "POSITION", aliases: ["POSITION"] },
];
const IDR_ENTRY_FIELDS = [
  {
    field: "emploc",
    label: "Emploc",
    aliases: [
      "EMPLOC",
      "EMP LOC",
      "EMPLOYEE LOCATION",
      "EMPCODE",
      "EMP CODE",
      "EMPLOYEE CODE",
    ],
    required: true,
  },
  {
    field: "fullname",
    label: "Full Name",
    aliases: ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
    required: true,
  },
  {
    field: "area",
    label: "Area",
    aliases: [
      "AREA",
      "AREA ASSIGNMENT",
      "AREA ASSIGNMENT/SECTION",
      "SECTION",
      "SECTION-BLDG",
      "SECTION/BLDG",
    ],
    type: "dropdown",
  },
  { field: "position", label: "Position", aliases: ["POSITION"], type: "dropdown" },
  {
    field: "offensedate",
    label: "Offense/Incident Date",
    aliases: ["OFFENSE/INCIDENT DATE", "OFFENSE DATE", "INCIDENT DATE"],
    type: "date",
    required: true,
  },
  { field: "month", label: "Month", aliases: ["MONTH"], type: "month" },
  {
    field: "noofinfractioncommitted",
    label: "No. of Infraction Committed",
    aliases: [
      "NO. OF INFRACTION COMMITTED",
      "NO OF INFRACTION COMMITTED",
      "NO. OF INFRACTIONS COMMITTED",
      "NUMBER OF INFRACTIONS COMMITTED",
    ],
    type: "dropdown",
  },
  {
    field: "articleviolation",
    label: "Article Violation",
    aliases: ["ARTICLE VIOLATION"],
  },
  {
    field: "infractions",
    label: "Infractions",
    aliases: ["INFRACTIONS"],
    type: "dropdown",
  },
  {
    field: "casedetail",
    label: "Case Detail",
    aliases: ["CASE DETAIL"],
    type: "dropdown",
  },
  {
    field: "casesubdetail",
    label: "Case Sub Detail",
    aliases: ["CASE SUB DETAIL", "CASE SUB-DETAIL", "CASE SUBDETAIL"],
    type: "dropdown",
  },
  {
    field: "disciplinaryaction",
    label: "Disciplinary Action",
    aliases: ["DISCIPLINARY ACTION"],
    type: "dropdown",
  },
  {
    field: "datenoticeexplainissued",
    label: "Date Notice to Explain (NTE) Issued",
    aliases: [
      "DATE NOTICE TO EXPLAIN (NTE) ISSUED",
      "DATE NOTICE TO EXPLAIN NTE ISSUED",
      "DATE OF NOTICE TO EXPLAIN ISSUED",
      "DATE NTE ISSUED",
    ],
    type: "date",
  },
  {
    field: "dateofnoticedecision",
    label: "Date of Notice of Decision",
    aliases: ["DATE OF NOTICE OF DECISION", "DATE NOTICE OF DECISION"],
    type: "date",
  },
  {
    field: "sectionheadapproveddateofsuspension",
    label: "Section Head Approved Date of Suspension",
    aliases: [
      "SECTION HEAD APPROVED DATE OF SUSPENSION",
      "SECTION HEAD APPROVED SUSPENSION DATE",
    ],
    type: "date",
  },
  { field: "status", label: "Status", aliases: ["STATUS"], type: "dropdown" },
  { field: "remarks", label: "Remarks", aliases: ["REMARKS"], type: "dropdown" },
];
const IDR_SUMMARY_COLUMNS = [
  {
    key: "fullName",
    label: "Employee's Name",
    aliases: ["EMPLOYEE'S NAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
  },
  { key: "position", label: "Position", aliases: ["POSITION"] },
  {
    key: "offenseDate",
    label: "Offense/Incident Date",
    aliases: ["OFFENSE/INCIDENT DATE", "OFFENSE DATE", "INCIDENT DATE"],
  },
  { key: "aging", label: "Aging", derived: true },
  {
    key: "infractionCount",
    label: "No. of Infraction Committed",
    aliases: [
      "NO. OF INFRACTION COMMITTED",
      "NO OF INFRACTION COMMITTED",
      "NO. OF INFRACTIONS COMMITTED",
      "NUMBER OF INFRACTIONS COMMITTED",
    ],
  },
  { key: "infractions", label: "Infractions", aliases: ["INFRACTIONS"] },
  { key: "caseDetail", label: "Case Detail", aliases: ["CASE DETAIL"] },
  {
    key: "disciplinaryAction",
    label: "Disciplinary Action",
    aliases: ["DISCIPLINARY ACTION"],
  },
  {
    key: "sectionHeadApprovedDate",
    label: "Section Head Approved Date of Suspension",
    aliases: [
      "SECTION HEAD APPROVED DATE OF SUSPENSION",
      "SECTION HEAD APPROVED SUSPENSION DATE",
    ],
  },
  { key: "remarks", label: "Remarks", aliases: ["REMARKS"] },
];
const IDR_SUMMARY_STATUS_COLUMNS = [
  { key: "servedclosed", label: "Served/Closed" },
  { key: "ongoing", label: "On Going" },
  { key: "pending", label: "Pending" },
  { key: "resigned", label: "Resigned" },
];
const IDR_MONTH_NAMES = [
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
const IDR_DROPDOWN_OPTIONS = {
  area: [
    "WIP",
    "WIP - SEASONAL",
    "COMPLIANCE",
    "CROSS TRAINEE - PM",
    "RELIEVER - GEN WORKER",
    "COMPLIANCE - RELIEVER",
    "FLO - BUFFER",
    "COORDINATOR",
    "SALES",
    "FLO",
    "RAW MAT",
    "PRE-WEIGHING",
    "PM",
    "WASHING AREA",
    "FG",
    "FG-SANDOVAL",
    "TRANSPORT",
  ],
  position: [
    "CROSSTRAINEE- PM STOCKMAN",
    "DRIVER",
    "EMPLOYEES SELLING",
    "ENCODER",
    "ENCODER/RUNNER",
    "ENCODER/STOCKMAN",
    "FG QC",
    "FORKLIFT OPERATOR",
    "FORKLIFT OPERATOR RM",
    "GALLON STICKERING",
    "GEN WORKER",
    "GEN WORKER - RELIEVER",
    "GENERAL WORKER",
    "HAPA MACHINE OPERATOR",
    "HELPER",
    "HYBRID FORKLIFT OPS/LINE LEADER",
    "ISSUANCE",
    "LAY OUTING",
    "LAYOUTING",
    "LIQUID PREPARATION",
    "LOCAL SALES COORDINATOR",
    "MACHINE LABELING",
    "MACHINE OPERATOR",
    "MANUAL LABELING",
    "MARKETING HELPER",
    "MIP ENCODER/ ONLINE SELLING",
    "ONLINE SELLING",
    "PALLET & CONTAINER CLEANER",
    "PICKER",
    "PILER",
    "POS OPERATOR",
    "PRINTING",
    "Q.C TAPING",
    "QC",
    "QC SAUCES",
    "RE Q.C",
    "RE-QC",
    "RE-QC STOCKMAN",
    "RECEIVER",
    "RECEIVER ENCODER",
    "RECEIVER/ASSIGNED AT SANDOVAL",
    "RECEIVING/ ISSUANCE ASST",
    "RELIEVER/BUFFER - FORKLIFT OPTR",
    "RUNNER/ENCODER",
    "SALES COORDINATOR",
    "SHIFT RECIEVER TL/ ORACLE ENCODER",
    "SHIFT RECIEVER/ ORACLE ENCODER",
    "SHIFT TEAM LEADER",
    "SHIFT TEAM LEADER/ RECEIVER",
    "SHRINK WRAPPING",
    "SHRINK WRAPPING M.O",
    "STICKERING",
    "STICKERING MIXES",
    "STICKERING MIXES TEAM LEADER",
    "STICKERING SAUCES",
    "STICKERING TEAM LEADER",
    "STOCKMAN",
    "STOCKMAN/CHECKER",
    "TEAM LEADER",
    "TEAM LEADER LABEL SAUCES",
    "TEAM LEADER MARIWASA",
    "TEAM LEADER SHRINK WRAPPE",
    "TEAM LEADER STOCKMAN",
    "UTILITY",
    "UTILITY COLD STORAGED",
    "WASHER",
    "WIP SEASONAL",
  ],
  noofinfractioncommitted: [
    "1ST OFFENSE",
    "2ND OFFENSE",
    "3RD OFFENSE",
    "4TH OFFENSE",
    "5TH OFFENSE",
  ],
  infractions: [
    "ATTENDANCE AND PUNCTUALITY",
    "ON PUBLIC HEALTH, SAFETY AND SECURITY",
    "INSUBORDINATION, DISOBEDIENCE AND OTHER MISBEHAVIOR",
    "NOT FOLLOWING COMPANY'S RULES AND REGULATIONS",
    "UNIFORM STANDARDS AND PERSONAL PROTECTIVE EQUIPMENT (PPE)",
    "DISCOURTESY/DISRESPECT/CONDUCT UNBECOMING/MISBEHAVIOR",
    "ACTS/OMISSIONS AND PENALTIES",
    "ON PUBLIC MORALS",
    "ON PUBLIC HEALTH, SAFETY AND SECURITY SECTION I (ON COMPANY PROPERTIES)",
    "OFFENSES AGAINST COMPANY INTERESTS",
    "MISBEHAVIOR",
    "UNJUSTIFIED DEVIATION FROM EXISTING COMPANY OR DEPARTMENTAL",
    "TAKING UNAUTHORIZED BREAK",
  ],
  casedetail: [
    "NOT FOLLOWING SAFETY MEASURES AND GOOD MANUFACTURING PRACTICES (GMP) AND SANITATION STANDARD OPERATING PROCEDURES (SSOP):",
    "TARDINESS",
    "ABSENT WITHOUT OFFICIAL LEAVE (AWOL) / UNEXCUSED ABSENCE",
    "NEGLIGENCE IN THE USE OF COMPANY EQUIPMENT",
    "NEGLIGENCE IN THE PERFORMANCE OF DUTY",
    "NOT FOLLOWING SAFETY MEASURES AND GOOD MANUFACTURING PRACTICES (GMP) AND SANITATION STANDARD OPERATING PROCEDURES (SSOP)",
    "LOITERING",
    "WAS FOUND IN POSSESSION OF A PROHIBITED ITEM",
    "UNAUTHORIZED USED OF COMPANY EQUIPMENT",
    "NEGLIGENCE IN THE PERFORMANCE OF ONE'S ASSIGNED DUTY.",
    "CONCEALING OR FAILING TO REPORT A KNOWN VIOLATION OF COMPANY POLICY.",
    "LOCKER ROOM VIOLATION",
    "NEGLIGENCE ON SAFETY PRECAUTIONS",
    "NEGLECT OF DUTY",
    "ABSENT WITHOUT OFFICIAL LEAVE (AWOL)",
    "SLEEPING DURING WORK HOURS",
    "NOT WEARING PERSONAL PROTECTIVE EQUIPMENT (PPE)",
    "DISRESPECT OF APPOINTED AUTHORITY",
    "PROHIBITED LOOSE ITEMS AND GMP/SAFETY COMPLIANCE.",
    "OFFENSES AGAINST PERSONS",
    "ALCOHOLISM",
    "NEGLIGENCE OR NEGLECT IN THE PERFORMANCE OF ONE'S ASSIGNED DUTIES",
    "NEGLIGENCE IN THE PERFORMANCE OF ONE'S ASSIGNED DUTIES.",
    "FOOD ITEMS",
    "NEGLECT IN THE CARE AND HANDLING OF COMPANY PROPERTY AND ASSETS RESULTING IN ACTUAL LOSS OR DAMAGE",
    "FOOD ITEMS ARE PROHIBITED INSIDE WAREHOUSES",
    "EMPLOYEES ARE STRICTLY PROHIBITED FROM USING SOCIAL MEDIA AND PERSONAL ELECTRONIC COMMUNICATIONS (INCLUDING SMS MESSAGES AND CELLULAR PHONE CALLS) DURING WORK HOURS UNLESS EXPRESSLY ALLOWED IN WRITING BY THEIR DEPARTMENT HEAD. PERFORMING ACTIVITIES WHICH ARE PERSONAL IN NATURE, DURING COMPANY TIME.",
    "NEGLIGENCE OR NEGLECT IN THE PERFORMANCE OF ONE'S ASSIGNED DUTIES.",
    "AWOL",
    "PROHIBITS UNAPPROVED FOOD, DRINKS, OR BEVERAGE CONTAINERS WITHIN NON-DESIGNATED",
    "IMPROPER PREPARATION OF PACKAGING MATERIALS",
    "AWOL ",
    "OVER BREAK TIME",
  ],
  casesubdetail: [
    "EMPLOYEE REPORTED AN INABILITY TO SECURE A COMMUTE TO THE WORKPLACE; ABSENCE IS MARKED AS UNEXCUSED PER COMPANY ATTENDANCE POLICY.",
    "EMPLOYEE WAS ABSENT WITHOUT PRIOR AUTHORIZATION TO ATTEND TO PERSONAL ADMINISTRATIVE MATTERS (PROCESSING OF CIVIL DOCUMENTS).",
    "EMPLOYEE WAS ABSENT WITHOUT PRIOR AUTHORIZATION TO ATTEND TO PERSONAL MATTERS.",
    "CAUGHT SITTING ON THE BOXES OF PRODUCTS.",
    "REPORTED LATE FOR WORK. THE EMPLOYEE WAS DENIED ENTRY AND THE SHIFT WAS MARKED AS AN UNAUTHORIZED ABSENCE.",
    "THE ABSENCE WAS TAKEN WITHOUT A SUBMITTED WRITTEN REQUEST OR OFFICIAL MANAGEMENT APPROVAL.",
    "NO INFORMATION REGARDING THE ABSENCE HAS BEEN RECEIVED.",
    "PARKED EQUIPMENT (PALLET MOVER) IN AN UNAUTHORIZED AREA, VIOLATING SAFETY PROTOCOLS REGARDING EQUIPMENT STORAGE.",
    "DURING THE PERFORMANCE OF ASSIGNED DUTIES, THE EMPLOYEE FAILED TO EXERCISE DUE CARE, RESULTING IN A SPILL OF RAW MATERIALS.",
    "NON-COMPLIANCE WITH ESTABLISHED SANITATION PROTOCOLS.",
    "CAUGHT SITTING ON THE WORKING AREA DURING WORKING HOURS",
    "REPORTED LATE FOR WORK.",
    "ABSENCE WAS DUE TO LATE WAKING, RESULTING IN FAILURE TO REPORT TO WORK.",
    "FOUND PROHIBITED ITEM (LOZENGES) INSIDE HER BAG",
    "THE EMPLOYEE FAILED TO REPORT FOR WORK DUE TO LACK OF SUFFICIENT PERSONAL BUDGET.",
    "ABSENCE WAS DUE TO WENT HOME TO THE PROVINCE WITHOUT PRIOR APPROVAL",
    "ABSENT DUE TO STOMACH PAIN - NO PRIOR NOTICE TO COORDINATOR",
    "INITIALLY, HE INFORMED MANAGEMENT THAT HE WOULD BE ARRIVING LATE DUE TO ATTENDING HIS CHILD'S SCHOOL AWARDING CEREMONY. HOWEVER, HE LATER COMMUNICATED THAT HE WOULD NO LONGER BE REPORTING FOR WORK THAT DAY.",
    "OPERATING A FORKLIFT UNIT WITHOUT AUTHORIZATION. CONSIDERING THAT YOU ARE NOT DESIGNATED NOR TRAINED AS A FORKLIFT OPERATOR.",
    "IDENTIFIED THAT THERE WAS A LOADING DISCREPANCY WAS FOUND TO BE SHORT BY 27 CASES. THE ORDERED QUANTITY WAS 149 CASES, HOWEVER ONLY 122 CASES WERE LOADED INTO THE CONTAINER.",
    "NOTED ON NON-DISCLOSURE OF UNAUTHORIZED FORKLIFT USAGE, DESPITE THE PERSONNEL HAVING PRIOR KNOWLEDGE OF THE SITUATION.",
    "DURING A RANDOM LOCKER AUDIT CONDUCTED ON FEBRUARY 14, 2026, IT WAS REPORTED THAT CANDY WRAPPERS WAS DISCOVERED INSIDE YOUR BAG STORED WITHIN YOUR ASSIGNED LOCKER.",
    "RECKLESS OPERATION OF FORKLIFT, LEADING TO A NEAR-COLLISION WITH A EMPLOYEE WITHIN THE AREA.",
    "UNABLE TO REPORT FOR DUTY DUE TO UNANTICIPATED VEHICLE MAINTENANCE ISSUES",
    "WRONG PRINTING OF MASTER CARTON.",
    "NOT FOLLOWED THE FIRST IN FIRST OUT (FIFO) PROCEDURE DURING ISSUANCE.",
    "ABSENT DUE TO DENTAL DISTRESS AND PHYSICAL MALAISE (HANGOVER).",
    "UNAUTHORIZED BREAK RESULTS IN A FAILURE TO PERFORM ASSIGNED TASKS",
    "WHILE PERFORMING LIFTING OPERATIONS, THE FORKLIFT OPERATOR INADVERTENTLY MADE CONTACT WITH THE RACKING SUPPORT, RESULTING IN A LOCALIZED COLLISION.",
    "PRESUMED THAT THERE WAS NO DUTY IN THE LIQUID PREPARATION AREA.",
    "NO INFORMATION REGARDING THE ABSENCE.",
    "UNABLE TO REPORT FOR DUTY DUE TO TRANSPORTATION DIFFICULTIES ENCOUNTERED DURING TRAVEL FROM QUEZON PROVINCE TO MANILA.",
    "NEGLIGENCE IN PERFORMING YOUR ASSIGNED DUTIES IS DEEMED UNJUSTIFIED, EVEN IF IT WAS UNINTENTIONAL. IT REMAINS YOUR RESPONSIBILITY TO ENSURE THAT YOUR TASKS ARE CARRIED OUT CORRECTLY AND THAT THE SAFETY OF THE PEOPLE AROUND YOU AND THE PRODUCT IS MAINTAINED.",
    "ACCIDENTALLY FELL TO THE GROUND 1 CASES OF BARBECUE MARINADE (11.83OZ)",
    "UNABLE TO RETURN FROM THE PROVINCE.",
    "BROUGHT HIS FATHER TO THE HOSPITAL (NO FURTHER INFORMATION PROVIDED).",
    "DURING ROUNDS OF GS COORDINATOR, YOU WERE FOUND SLEEPING AT B5 IN THE FG AREA.",
    "FAILED TO WEAR HAIRNET AND SAFETY VEST.",
    "ABSENT WITHOUT PRIOR NOTICE AND AUTHORIZATION.",
    "DISRESPECTFUL CONDUCT TOWARD HIS COORDINATOR DURING AN INQUIRY IN HIS UNAUTHORIZED SLEEPING DURING SHIFT HOURS AND NON-COMPLIANCE ON WEARING REQUIRED PPE.",
    "NON-COMPLIANCE WITH PPE PROTOCOL (NOT WEARING SAFETY VEST)",
    "REPORTED LATE FOR WORK.",
    "POSSESSION OF PROHIBITED LOOSE ITEM INSIDE WAREHOUSE (COINS).",
    "THE ENROLLMENT OF HIS CHILD HAS NOT YET BEEN COMPLETED; HOWEVER, THERE IS NO OFFICIALLY APPROVED LEAVE FROM THE COORDINATOR.",
    "THE EMPLOYEE FILED A LEAVE REQUEST TO CELEBRATE HIS SPOUSE'S BIRTHDAY; HOWEVER, THE REQUEST WAS NOT APPROVED DUE TO OPERATIONAL MANPOWER REQUIREMENTS. DESPITE THE DISAPPROVAL OF THE LEAVE APPLICATION, THE EMPLOYEE STILL FAILED TO REPORT FOR WORK AS SCHEDULED.",
    "ABSENT WITHOUT OFFICIAL LEAVE OR PRIOR APPROVAL FROM THE COORDINATOR TO OBTAIN A DRIVER'S LICENSE AND PURCHASE A MOTORCYCLE.",
    "UNEXCUSED ABSENCE DUE TO UNAUTHORIZED OUT-OF-TOWN TRAVEL, CHARACTERIZED BY A FAILURE TO FILE AN OFFICIAL LEAVE OF ABSENCE AND LACK OF COORDINATOR APPROVAL.",
    "DISCOURTESY, DISRESPECT AGAINST AN OFFICER.",
    "REPORTING FOR WORK UNDER THE INFLUENCE OF ALCOHOL.",
    "THE EMPLOYEE GAVE PRIOR NOTICE REGARDING THEIR ABSENCE; HOWEVER, NO OFFICIAL LEAVE FORM WAS FILED.",
    "FOUND ASLEEP WHILE ON DUTY IN THE MOTOR POOL AREA",
    "ABSENT WITHOUT OFFICIAL LEAVE OR PRIOR APPROVAL FROM THE COORDINATOR DUE TO PERSONAL PROBLEM.",
    "FAILURE TO EXERCISE REASONABLE CARE/DILIGENCE DURING THE RECEIVING PROCESS, RESULTING IN UNINTENDED INVENTORY ERRORS ACROSS LEGACY AND ORACLE SYSTEMS.",
    "FAILED TO SECURE BACK-TO-WORK CLEARANCE AND WAS DENIED ENTRY TO THE PLANT DUE TO A MISSING COMPANY ID.",
    "COLLIDED WITH WAREHOUSE RACKING, RESULTING IN DEFORMATION",
    "STORING FLAVORED DRINKS (COFFEE) OUTSIDE OF DESIGNATED AREAS.",
    "POSSESSION OF PROHIBITED LOOSE ITEM INSIDE WAREHOUSE (COINS AND PAPER BILLS).",
    "INVOLVEMENT IN THE EQUIPMENT DAMAGE INVOLVING THE B3 PALLET MOVER AS ONE OF ITS DESIGNATED USERS",
    "UNAUTHORIZED ITEMS WERE DISCOVERED AT THEIR DESIGNATED WORKSTATION DURING AN INSPECTION.",
    "UNABLE TO REPORT FOR WORK TODAY DUE TO THE UNAVAILABILITY OF WATER AT THEIR PLACE OF RESIDENCE.",
    "HE TOOK A SICK LEAVE, BUT HAS NOT SUBMITTED THE REQUIRED FIT-TO-WORK CERTIFICATE TO SUPPORT THE ABSENCE",
    "SEEN USING A PERSONAL PHONE INSIDE THE SANDOVAL OFFICE DURING WORK HOURS.",
    "PRODUCTS DECLARED AS LEAKING HAVE BEEN SENT FOR STICKERING",
    "NO INFO",
    "A PLASTIC MINERAL BOTTLE WAS DISCOVERED INSIDE A CRATE WITHIN THE WAREHOUSE PREMISES.",
    "WOKE UP LATE",
    "UNABLE TO REPORT FOR DUTY DUE TO A FAILURE TO PRESENT THEIR COMPANY IDENTIFICATION CARD UPON ENTRY.",
    "SLEEPING WHILE ON DUTY",
    "IMPROPER PREPARATION OF PACKAGING MATERIALS",
    "ABSENT WITHOUT OFFICIAL LEAVE",
    "OVER BREAK ON EARLY MORNING BREAK",
  ],
  disciplinaryaction: [
    "2 DAYS SUSPENSION",
    "1 DAY SUSPENSION",
    "WRITTEN WARNING",
    "3 DAYS SUSPENSION",
    "4 DAYS SUSPENSION",
    "3 DAYS SUSPENSON",
    "6 DAYS SUSPENSION",
    "2 DAY SUSPENSION",
    "DISMISSAL",
  ],
  status: ["OPEN", "CLOSED"],
  remarks: ["SERVED/CLOSED", "ON GOING", "PENDING", "RESIGNED"],
};
const TARDINESS_EDITABLE_FIELDS = [
  { field: "timein", label: "TIME IN", aliases: ["TIME IN"] },
  { field: "lateperminute", label: "LATE PER MINUTE", aliases: ["LATE PER MINUTE"] },
  { field: "label", label: "LABEL", aliases: ["LABEL"] },
  {
    field: "occurrence",
    label: "OCCURRENCE",
    aliases: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
  },
  {
    field: "statusidr",
    label: "STATUS / IDR",
    aliases: ["STATUS / IDR", "STATUS IDR"],
    options: [
      { value: "", label: "(EMPTY)" },
      { value: "TRANSFER", label: "TRANSFER" }
    ]
  },
  {
    field: "transfertoidr",
    label: "TRANSFER TO IDR",
    aliases: ["TRANSFER TO IDR"],
    options: [
      { value: "", label: "SELECT YES OR NO", disabled: true },
      { value: "YES", label: "YES" },
      { value: "NO", label: "NO" }
    ]
  }
];
const TARDINESS_LATE_RANGES = {
  "0": "1-10",
  "1": "11-20",
  "2": "21-30",
  "3": "31-40",
  "4": "41-50",
  "5": "51-60",
  "6": "60 ONWARDS"
};
const TARDINESS_SUMMARY_RANGES = ["0", "1", "2", "3", "4", "5", "6"]
  .map((label) => TARDINESS_LATE_RANGES[label]);
const ATTENDANCE_CELL_CATEGORIES = ["√", "AB", "LV", "SPD", "NON OPS", "UA", "SL", "EL", "NS", "RDOD"];
const ATTENDANCE_SUMMARY_ROWS = [
  { label: "AM" },
  { label: "PM" },
  { label: "DAILY TOTAL ABSENT", status: "AB" },
  { label: "DAILY TOTAL UNAUTHORIZED ABSENT", status: "UA" },
  { label: "DAILY TOTAL LEAVE", status: "LV" },
  { label: "DAILY TOTAL SICK LEAVE", status: "SL" },
  { label: "DAILY TOTAL EMERGENCY LEAVE", status: "EL" },
  { label: "DAILY TOTAL SUSPENDED", status: "SPD" },
];
const ATTENDANCE_SHIFT_OPTIONS = ["AM", "PM"];
const REPORT_STATUS_LEGEND = [
  { label: "PRESENT", code: "√" },
  { label: "UNAUTHORIZED ABSENT", code: "UA" },
  { label: "ABSENT", code: "AB" },
  { label: "SICK LEAVE", code: "SL" },
  { label: "LEAVE", code: "LV" },
  { label: "EMERGENCY LEAVE", code: "EL" },
  { label: "SUSPENDED", code: "SPD" },
  { label: "NO SCHEDULE", code: "NS" },
  { label: "NON OPS", code: "NON OPS" },
  { label: "RDOD", code: "RDOD" }
];
const SIL_SUMMARY_COLUMNS = [
  { label: "NO", aliases: ["NO", "NUMBER", "SERIAL NO"] },
  { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
  { label: "FULL NAME", aliases: ["FULL NAME", "EMPLOYEE NAME", "NAME"] },
  { label: "AREA", aliases: ["AREA", "AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "SECTION"] },
  { label: "POSITION", aliases: ["POSITION"] },
  { label: "DATE HIRED", aliases: ["DATE HIRED", "DATE OF HIRE", "HIRING DATE"] },
  { label: "RATE", aliases: ["RATE"] }
];
const BUILT_IN_DASHBOARD_TITLES = {
  manning: "PLANTILLA",
  sil: "SIL",
  masterlist: "MASTERLIST",
  attendance: "ATTENDANCE",
  others: "REPORTS",
  "dashboard 1": "M.O.M",
  "dashboard 2": "TARDINESS MONITORING",
  "dashboard 3": "ABSENT MONITORING",
  "leave monitoring": "LEAVE MONITORING",
  "dashboard 5": "INCIDENT DEVIATION REPORT"
};

const state = {
  checkingAppAssets: false,
  lastAppAssetCheckAt: 0,
  user: null,
  profile: null,
  sources: [],
  activeCategory: "",
  activeDashboard: "manning",
  changingPassword: false,
  manningSectionSummaryOpen: false,
  manningSummaryEdits: {},
  manningSummarySaveQueue: Promise.resolve(),
  manningSummarySaveVersion: 0,
  manningSummarySaveCount: 0,
  manningSummaryLoadToken: 0,
  spreadsheetId: "",
  sheetName: "",
  headerRowNumber: 0,
  sheets: [],
  headers: [],
  rows: [],
  rowIndexByReference: new Map(),
  rawRows: [],
  displayRows: [],
  manningReferenceEmployees: new Map(),
  manningReferenceIncompleteCodes: [],
  manningReferenceAreaOptions: [],
  manningReferencePositionOptions: [],
  masterlistStatusCounts: null,
  dashboardDropdownOptions: {},
  dashboardHiddenDropdownOptions: {},
  dropdownOptionContext: null,
  savingDropdownOption: false,
  rowNumbers: [],
  memberReportSeparatedTable: null,
  memberReportNotice: "",
  masterlistSummaryOpen: false,
  masterlistAttritionOpen: false,
  reportsClientRequiredByArea: new Map(),
  reportsClientRequiredNotice: "",
  momWeekFilterManuallySelected: false,
  momCurrentMeetingStartRowNumber: null,
  momDraftRows: [],
  savingMomRows: false,
  savingMomCells: 0,
  editingEmpCode: null,
  editingRowNumber: null,
  masterlistEditMode: null,
  leaveEmployeeLookupRequest: 0,
  openingRow: false,
  savingRow: false,
  readingMikaUpload: false,
  savingMikaUpload: false,
  mikaUploadRows: null,
  mikaUploadReadToken: 0,
  deletingRow: false,
  isRefreshing: false,
  isAttendanceSummaryLoading: false,
  tardinessEditRowIndex: null,
  savingTardinessRow: false,
  savingTardinessEntry: false,
  tardinessEmployeeLookupTimer: null,
  tardinessEmployeeLookupRequest: 0,
  rowEmployeeLookupTimer: null,
  rowEmployeeLookupRequest: 0,
  tardinessSummaryRows: [],
  searchRenderTimer: null,
  dataLoadId: 0,
  appUpdatePending: false,
  tableProgress: 0,
  tableProgressTimer: null,
  tableProgressHideTimer: null
};

function getStateRowIndex(row) {
  return state.rowIndexByReference.get(row) ?? -1;
}

function cancelScheduledSearchRender() {
  if (state.searchRenderTimer !== null) {
    window.clearTimeout(state.searchRenderTimer);
    state.searchRenderTimer = null;
  }
}

try {
  [
    "apps-google-sheets-api-key",
    "apps-google-spreadsheet-sources",
    "apps-google-active-spreadsheet-category",
    "apps-google-client-id",
    "apps-google-spreadsheet-id",
    "apps-google-spreadsheet-url",
    "apps-google-sheet-name"
  ].forEach((key) => localStorage.removeItem(key));
} catch (error) {
  console.warn("Could not clear obsolete public spreadsheet settings:", error);
}

const els = {
  manningDashboardView: document.querySelector("#manningDashboardView"),
  comingSoonView: document.querySelector("#comingSoonView"),
  comingSoonTitle: document.querySelector("#comingSoonTitle"),
  sourceSelect: document.querySelector("#sourceSelect"),
  dashboardNav: document.querySelector(".nav"),
  dashboardTitle: document.querySelector(".topbar h1"),
  sheetSelect: document.querySelector("#sheetSelect"),
  attendanceFromDateLabel: document.querySelector("#attendanceFromDateLabel"),
  attendanceFromDate: document.querySelector("#attendanceFromDate"),
  attendanceToDateLabel: document.querySelector("#attendanceToDateLabel"),
  attendanceToDate: document.querySelector("#attendanceToDate"),
  momWeekFilterLabel: document.querySelector("#momWeekFilterLabel"),
  momWeekFilter: document.querySelector("#momWeekFilter"),
  reportsFromDateLabel: document.querySelector("#reportsFromDateLabel"),
  reportsFromDate: document.querySelector("#reportsFromDate"),
  reportsToDateLabel: document.querySelector("#reportsToDateLabel"),
  reportsToDate: document.querySelector("#reportsToDate"),
  sectionFilterLabel: document.querySelector("#sectionFilterLabel"),
  sectionFilterSelect: document.querySelector("#sectionFilterSelect"),
  manningSectionSummaryTopButton: document.querySelector("#manningSectionSummaryTopButton"),
  memberReportView: document.querySelector("#memberReportView"),
  memberReportNotice: document.querySelector("#memberReportNotice"),
  masterlistSummaryToolbar: document.querySelector("#masterlistSummaryToolbar"),
  masterlistSummaryButton: document.querySelector("#masterlistSummaryButton"),
  leaveSummaryButton: document.querySelector("#leaveSummaryButton"),
  leaveSummaryDialog: document.querySelector("#leaveSummaryDialog"),
  closeLeaveSummaryButton: document.querySelector("#closeLeaveSummaryButton"),
  leaveSummaryNotice: document.querySelector("#leaveSummaryNotice"),
  leaveTypeSummaryHead: document.querySelector("#leaveTypeSummaryHead"),
  leaveTypeSummaryBody: document.querySelector("#leaveTypeSummaryBody"),
  leaveStatusSummaryHead: document.querySelector("#leaveStatusSummaryHead"),
  leaveStatusSummaryBody: document.querySelector("#leaveStatusSummaryBody"),
  manningSectionSummaryPage: document.querySelector("#manningSectionSummaryPage"),
  manningSectionSummaryChartButton: document.querySelector("#manningSectionSummaryChartButton"),
  closeManningSectionSummaryButton: document.querySelector("#closeManningSectionSummaryButton"),
  manningSectionSummaryNotice: document.querySelector("#manningSectionSummaryNotice"),
  manningSectionSummaryHead: document.querySelector("#manningSectionSummaryHead"),
  manningSectionSummaryBody: document.querySelector("#manningSectionSummaryBody"),
  manningSectionSummaryTableView: document.querySelector("#manningSectionSummaryTableView"),
  manningSectionSummaryChartView: document.querySelector("#manningSectionSummaryChartView"),
  manningSummaryTotalRequired: document.querySelector("#manningSummaryTotalRequired"),
  manningSummaryTotalActive: document.querySelector("#manningSummaryTotalActive"),
  manningSummaryBarChart: document.querySelector("#manningSummaryBarChart"),
  manningSummaryPieChart: document.querySelector("#manningSummaryPieChart"),
  manningSummaryPieLegend: document.querySelector("#manningSummaryPieLegend"),
  manningSummaryHeatmap: document.querySelector("#manningSummaryHeatmap"),
  changePasswordButton: document.querySelector("#changePasswordButton"),
  changePasswordDialog: document.querySelector("#changePasswordDialog"),
  changePasswordForm: document.querySelector("#changePasswordForm"),
  currentPasswordInput: document.querySelector("#currentPasswordInput"),
  newAccountPasswordInput: document.querySelector("#newAccountPasswordInput"),
  confirmAccountPasswordInput: document.querySelector("#confirmAccountPasswordInput"),
  changePasswordMessage: document.querySelector("#changePasswordMessage"),
  closeChangePasswordButton: document.querySelector("#closeChangePasswordButton"),
  cancelChangePasswordButton: document.querySelector("#cancelChangePasswordButton"),
  submitChangePasswordButton: document.querySelector("#submitChangePasswordButton"),
  idrSummaryButton: document.querySelector("#idrSummaryButton"),
  idrSummaryDialog: document.querySelector("#idrSummaryDialog"),
  closeIdrSummaryButton: document.querySelector("#closeIdrSummaryButton"),
  idrSummaryHead: document.querySelector("#idrSummaryHead"),
  idrSummaryBody: document.querySelector("#idrSummaryBody"),
  idrSummaryNotice: document.querySelector("#idrSummaryNotice"),
  idrDashboardSummaries: document.querySelector("#idrDashboardSummaries"),
  idrDashboardSummaryNotice: document.querySelector("#idrDashboardSummaryNotice"),
  idrSummaryAreaFilter: document.querySelector("#idrSummaryAreaFilter"),
  idrCaseSummaryTable: document.querySelector("#idrCaseSummaryTable"),
  idrCaseSummaryBody: document.querySelector("#idrCaseSummaryBody"),
  idrAreaSummaryTable: document.querySelector("#idrAreaSummaryTable"),
  idrAreaSummaryBody: document.querySelector("#idrAreaSummaryBody"),
  closeMasterlistSummaryButton: document.querySelector("#closeMasterlistSummaryButton"),
  masterlistAttritionButton: document.querySelector("#masterlistAttritionButton"),
  masterlistAttritionView: document.querySelector("#masterlistAttritionView"),
  closeMasterlistAttritionButton: document.querySelector("#closeMasterlistAttritionButton"),
  masterlistAttritionNotice: document.querySelector("#masterlistAttritionNotice"),
  masterlistAttritionFromDate: document.querySelector("#masterlistAttritionFromDate"),
  masterlistAttritionToDate: document.querySelector("#masterlistAttritionToDate"),
  masterlistAttritionMonth: document.querySelector("#masterlistAttritionMonth"),
  masterlistAttritionYear: document.querySelector("#masterlistAttritionYear"),
  masterlistAttritionReason: document.querySelector("#masterlistAttritionReason"),
  masterlistAttritionTotal: document.querySelector("#masterlistAttritionTotal"),
  masterlistAttritionBody: document.querySelector("#masterlistAttritionBody"),
  activeMemberTotalHC: document.querySelector("#activeMemberTotalHC"),
  activeMemberMonth: document.querySelector("#activeMemberMonth"),
  activeMemberYear: document.querySelector("#activeMemberYear"),
  activeMemberReportBody: document.querySelector("#activeMemberReportBody"),
  inactiveMemberMonth: document.querySelector("#inactiveMemberMonth"),
  inactiveMemberYear: document.querySelector("#inactiveMemberYear"),
  inactiveMemberTotalHC: document.querySelector("#inactiveMemberTotalHC"),
  inactiveMemberReportBody: document.querySelector("#inactiveMemberReportBody"),
  tableCard: document.querySelector("#tableCard"),
  refreshButton: document.querySelector("#refreshButton"),
  refreshButtonLabel: document.querySelector("#refreshButtonLabel"),
  tableLoading: document.querySelector("#tableLoading"),
  tableProgressPercent: document.querySelector("#tableProgressPercent"),
  tableProgressBar: document.querySelector("#tableProgressBar"),
  searchInput: document.querySelector("#searchInput"),
  attendanceSummaryButton: document.querySelector("#attendanceSummaryButton"),
  attendanceSummaryDialog: document.querySelector("#attendanceSummaryDialog"),
  attendanceSummaryDate: document.querySelector("#attendanceSummaryDate"),
  closeAttendanceSummaryButton: document.querySelector("#closeAttendanceSummaryButton"),
  attendanceSummaryNotice: document.querySelector("#attendanceSummaryNotice"),
  attendanceSummaryBody: document.querySelector("#attendanceSummaryBody"),
  attendanceSummaryTotal: document.querySelector("#attendanceSummaryTotal"),
  tableAddButton: document.querySelector("#tableAddButton"),
  mikaUploadButton: document.querySelector("#mikaUploadButton"),
  momCurrentMeetingSection: document.querySelector("#momCurrentMeetingSection"),
  momCurrentMeetingHead: document.querySelector("#momCurrentMeetingHead"),
  momCurrentMeetingBody: document.querySelector("#momCurrentMeetingBody"),
  momAddRowButton: document.querySelector("#momAddRowButton"),
  momSaveRowsButton: document.querySelector("#momSaveRowsButton"),
  rowDialog: document.querySelector("#rowDialog"),
  mikaUploadDialog: document.querySelector("#mikaUploadDialog"),
  mikaUploadForm: document.querySelector("#mikaUploadForm"),
  mikaUploadFile: document.querySelector("#mikaUploadFile"),
  mikaUploadFileName: document.querySelector("#mikaUploadFileName"),
  mikaUploadRowCount: document.querySelector("#mikaUploadRowCount"),
  mikaUploadMessage: document.querySelector("#mikaUploadMessage"),
  closeMikaUploadButton: document.querySelector("#closeMikaUploadButton"),
  cancelMikaUploadButton: document.querySelector("#cancelMikaUploadButton"),
  submitMikaUploadButton: document.querySelector("#submitMikaUploadButton"),
  rowForm: document.querySelector("#rowForm"),
  rowAddHeader: document.querySelector("#rowAddHeader"),
  rowEditHeader: document.querySelector("#rowEditHeader"),
  rowDialogTitle: document.querySelector("#rowDialogTitle"),
  rowEmployeeAvatar: document.querySelector("#rowEmployeeAvatar"),
  rowEmployeeName: document.querySelector("#rowEmployeeName"),
  rowEmployeeCode: document.querySelector("#rowEmployeeCode"),
  rowHelp: document.querySelector("#rowHelp"),
  rowFields: document.querySelector("#rowFields"),
  rowMessage: document.querySelector("#rowMessage"),
  saveRowButton: document.querySelector("#saveRowButton"),
  manageUsersLink: document.querySelector("#manageUsersLink"),
  logoutButton: document.querySelector("#logoutButton"),
  tableHead: document.querySelector("#tableHead"),
  tableBody: document.querySelector("#tableBody"),
  emptyState: document.querySelector("#emptyState"),
  readOnlyNotice: document.querySelector("#readOnlyNotice"),
  totalCount: document.querySelector("#totalCount"),
  visibleCount: document.querySelector("#visibleCount"),
  totalCountLabel: document.querySelector("#totalCountLabel"),
  visibleCountLabel: document.querySelector("#visibleCountLabel"),
  lastUpdated: document.querySelector("#lastUpdated"),
  statsGrid: document.querySelector(".stats-grid"),
  statsGridAnchor: document.querySelector("#statsGridAnchor"),
  summaryToolbarLeft: document.querySelector(".summary-toolbar-left"),
  tableToolbarActions: document.querySelector(".table-toolbar-actions"),
  tardinessSummaryAction: document.querySelector("#tardinessSummaryAction"),
  tardinessSummaryButton: document.querySelector("#tardinessSummaryButton"),
  tardinessSummaryDialog: document.querySelector("#tardinessSummaryDialog"),
  tardinessSummaryDialogTitle: document.querySelector("#tardinessSummaryDialogTitle"),
  tableToolbar: document.querySelector(".table-toolbar"),
  closeTardinessSummaryButton: document.querySelector("#closeTardinessSummaryButton"),
  tardinessSummaryHead: document.querySelector("#tardinessSummaryHead"),
  tardinessSummaryBody: document.querySelector("#tardinessSummaryBody"),
  tardinessSummaryNotice: document.querySelector("#tardinessSummaryNotice"),
  tardinessAreaFilter: document.querySelector("#tardinessAreaFilter"),
  tardinessAreaFilterControl: document.querySelector("#tardinessAreaFilterControl"),
  absentEntryFilterBy: document.querySelector("#absentEntryFilterBy"),
  absentEntryFilterByControl: document.querySelector("#absentEntryFilterByControl"),
  absentEntryFilterValue: document.querySelector("#absentEntryFilterValue"),
  absentEntryFilterValueControl: document.querySelector("#absentEntryFilterValueControl"),
  absentEntryFilterValueTitle: document.querySelector("#absentEntryFilterValueTitle"),
  tardinessAreaDetailTitle: document.querySelector("#tardinessAreaDetailTitle"),
  tardinessAreaDetailSection: document.querySelector(".tardiness-area-detail"),
  tardinessAreaDetailHead: document.querySelector("#tardinessAreaDetailHead"),
  tardinessAreaDetailBody: document.querySelector("#tardinessAreaDetailBody"),
  tardinessAreaDetailNotice: document.querySelector("#tardinessAreaDetailNotice"),
  tardinessAddEntryButton: document.querySelector("#tardinessAddEntryButton"),
  tardinessEntryDialog: document.querySelector("#tardinessEntryDialog"),
  tardinessEntryForm: document.querySelector("#tardinessEntryForm"),
  tardinessEntryEyebrow: document.querySelector("#tardinessEntryEyebrow"),
  tardinessEntryHelp: document.querySelector("#tardinessEntryHelp"),
  tardinessEntryFields: document.querySelector("#tardinessEntryFields"),
  tardinessEntryMessage: document.querySelector("#tardinessEntryMessage"),
  tardinessEntryCloseButton: document.querySelector("#tardinessEntryCloseButton"),
  tardinessEntryCancelButton: document.querySelector("#tardinessEntryCancelButton"),
  tardinessEntrySaveButton: document.querySelector("#tardinessEntrySaveButton"),
  tardinessEntryLateRange: document.querySelector("#tardinessEntryLateRange"),
  silReportPanel: document.querySelector("#silReportPanel"),
  silMonthSelect: document.querySelector("#silMonthSelect"),
  silYearSelect: document.querySelector("#silYearSelect"),
  silTotalAmount: document.querySelector("#silTotalAmount"),
  reportsSilChartPanel: document.querySelector("#reportsSilChartPanel"),
  reportsSilMonthSelect: document.querySelector("#reportsSilMonthSelect"),
  reportsSilYearSelect: document.querySelector("#reportsSilYearSelect"),
  reportsSilChartNotice: document.querySelector("#reportsSilChartNotice"),
  reportsSilChart: document.querySelector("#reportsSilChart"),
  tableSearchWrap: document.querySelector("#tableSearchWrap"),
  momSummaryStats: document.querySelector("#momSummaryStats"),
  momSummaryTotal: document.querySelector("#momSummaryTotal"),
  momSummaryPending: document.querySelector("#momSummaryPending"),
  momSummaryPendingPercent: document.querySelector("#momSummaryPendingPercent"),
  momSummaryOngoing: document.querySelector("#momSummaryOngoing"),
  momSummaryOngoingPercent: document.querySelector("#momSummaryOngoingPercent"),
  momSummaryDone: document.querySelector("#momSummaryDone"),
  momSummaryAccomplishment: document.querySelector("#momSummaryAccomplishment"),
  summaryReportButton: document.querySelector("#summaryReportButton"),
  summaryReportDialog: document.querySelector("#summaryReportDialog"),
  closeSummaryReportButton: document.querySelector("#closeSummaryReportButton"),
  summaryReportHead: document.querySelector("#summaryReportHead"),
  summaryReportBody: document.querySelector("#summaryReportBody"),
  summaryReportLegend: document.querySelector("#summaryReportLegend"),
  summaryReportNotice: document.querySelector("#summaryReportNotice"),
  silPrintButton: document.querySelector("#silPrintButton"),
  silExcelButton: document.querySelector("#silExcelButton"),
  silPdfButton: document.querySelector("#silPdfButton"),
  connectionLabel: document.querySelector("#connectionLabel"),
  detailsDrawer: document.querySelector("#detailsDrawer"),
  detailsAvatar: document.querySelector("#detailsAvatar"),
  detailsTitle: document.querySelector("#detailsTitle"),
  detailsSubtitle: document.querySelector("#detailsSubtitle"),
  detailsFields: document.querySelector("#detailsFields"),
  detailsEditActions: document.querySelector("#detailsEditActions"),
  cancelDetailsEditButton: document.querySelector("#cancelDetailsEditButton"),
  saveDetailsEditButton: document.querySelector("#saveDetailsEditButton"),
  closeDetailsDrawerButton: document.querySelector("#closeDetailsDrawerButton"),
  noticeDialog: document.querySelector("#noticeDialog"),
  noticeTitle: document.querySelector("#noticeTitle"),
  noticeMessage: document.querySelector("#noticeMessage"),
  dropdownOptionsDialog: document.querySelector("#dropdownOptionsDialog"),
  dropdownOptionsTitle: document.querySelector("#dropdownOptionsTitle"),
  dropdownOptionsDescription: document.querySelector("#dropdownOptionsDescription"),
  dropdownOptionsForm: document.querySelector("#dropdownOptionsForm"),
  dropdownOptionsInput: document.querySelector("#dropdownOptionsInput"),
  dropdownOptionsMessage: document.querySelector("#dropdownOptionsMessage"),
  dropdownOptionsList: document.querySelector("#dropdownOptionsList"),
  dropdownOptionsCount: document.querySelector("#dropdownOptionsCount"),
  addDropdownOptionButton: document.querySelector("#addDropdownOptionButton"),
  closeDropdownOptionsButton: document.querySelector("#closeDropdownOptionsButton"),
  doneDropdownOptionsButton: document.querySelector("#doneDropdownOptionsButton"),
  confirmDialog: document.querySelector("#confirmDialog"),
  confirmMessage: document.querySelector("#confirmMessage")
};

document.querySelectorAll('input[type="date"]').forEach((input) => {
  const label = input.closest("label");
  const labelText = label?.firstChild?.textContent?.trim() || "Date";
  attachFormattedDatePicker(input, labelText);
});

document.querySelectorAll("select[data-monitoring-entry-field]").forEach((select) => {
  const field = select.dataset.monitoringEntryField;
  const label = select.closest("label")?.firstChild?.textContent?.trim() || field;
  addDropdownOptionEditor(select, field, label);
});

renderSourceOptions();
els.connectionLabel.textContent = "Checking sign-in...";
window.setTimeout(checkForAppAssetUpdates, 2000);
window.addEventListener("online", checkForAppAssetUpdates);
window.addEventListener("focus", checkForAppAssetUpdates);
document.addEventListener("visibilitychange", () => {
  if (!document.hidden) checkForAppAssetUpdates();
});
window.setInterval(checkForAppAssetUpdates, 30 * 60 * 1000);
els.rowDialog.addEventListener("close", applyPendingAppUpdate);
els.mikaUploadDialog.addEventListener("close", () => {
  state.mikaUploadReadToken += 1;
  state.readingMikaUpload = false;
  state.mikaUploadRows = null;
  updateCrudControls();
  applyPendingAppUpdate();
});
els.mikaUploadDialog.addEventListener("cancel", (event) => {
  if (state.savingMikaUpload) event.preventDefault();
});
els.summaryReportDialog.addEventListener("close", applyPendingAppUpdate);
els.leaveSummaryDialog.addEventListener("close", applyPendingAppUpdate);
els.idrSummaryDialog.addEventListener("close", applyPendingAppUpdate);
els.attendanceSummaryDialog.addEventListener("close", applyPendingAppUpdate);
els.tardinessSummaryDialog.addEventListener("close", applyPendingAppUpdate);
els.tardinessEntryDialog.addEventListener("close", applyPendingAppUpdate);
els.tardinessEntryDialog.addEventListener("cancel", (event) => {
  if (state.savingTardinessEntry) event.preventDefault();
});
els.detailsDrawer.addEventListener("close", () => {
  state.tardinessEditRowIndex = null;
  if (!state.savingTardinessRow) applyPendingAppUpdate();
});
els.noticeDialog.addEventListener("close", applyPendingAppUpdate);
els.dropdownOptionsDialog.addEventListener("close", () => {
  state.dropdownOptionContext = null;
  state.savingDropdownOption = false;
  applyPendingAppUpdate();
});
els.dropdownOptionsDialog.addEventListener("cancel", (event) => {
  if (state.savingDropdownOption) event.preventDefault();
});
els.dropdownOptionsForm.addEventListener("submit", saveDropdownOption);
els.closeDropdownOptionsButton.addEventListener("click", closeDropdownOptionsDialog);
els.doneDropdownOptionsButton.addEventListener("click", closeDropdownOptionsDialog);
els.summaryReportButton.addEventListener("click", () => {
  renderSummaryReport(filteredRows());
  els.summaryReportDialog.showModal();
});
els.leaveSummaryButton.addEventListener("click", () => {
  if (!isLeaveMonitoringSheet()) return;
  renderLeaveMonitoringSummary();
  els.leaveSummaryDialog.showModal();
});
els.closeLeaveSummaryButton.addEventListener("click", () =>
  els.leaveSummaryDialog.close()
);
els.manningSectionSummaryTopButton.addEventListener("click", () => {
  openManningSectionSummaryPage();
});
els.manningSectionSummaryChartButton.addEventListener("click", () => {
  const showChart = els.manningSectionSummaryChartView.classList.contains("hidden");
  els.manningSectionSummaryChartView.classList.toggle("hidden", !showChart);
  els.manningSectionSummaryTableView.classList.toggle("hidden", showChart);
  els.manningSectionSummaryChartButton.textContent =
    showChart ? "SHOW TABLE" : "SHOW CHART";
  els.manningSectionSummaryChartButton.setAttribute(
    "aria-pressed",
    String(showChart),
  );
});
els.closeManningSectionSummaryButton.addEventListener("click", () =>
  closeManningSectionSummaryPage()
);
els.masterlistSummaryButton.addEventListener("click", async () => {
  if (!isMasterlistTemplateSheet()) return;
  state.masterlistAttritionOpen = false;
  state.masterlistSummaryOpen = true;
  updateMemberReportVisibility();
  await loadMemberReportSeparatedSheet();
  renderTable();
});
els.closeMasterlistSummaryButton.addEventListener("click", () => {
  state.masterlistSummaryOpen = false;
  renderTable();
});
els.masterlistAttritionButton.addEventListener("click", async () => {
  if (!isMasterlistTemplateSheet()) return;
  state.masterlistSummaryOpen = false;
  state.masterlistAttritionOpen = true;
  updateMemberReportVisibility();
  await loadMemberReportSeparatedSheet();
  renderTable();
});
els.closeMasterlistAttritionButton.addEventListener("click", () => {
  state.masterlistAttritionOpen = false;
  renderTable();
});
[
  els.masterlistAttritionFromDate,
  els.masterlistAttritionToDate,
  els.masterlistAttritionMonth,
  els.masterlistAttritionYear,
  els.masterlistAttritionReason,
].forEach((filter) => filter.addEventListener("change", renderTable));
els.closeSummaryReportButton.addEventListener("click", () =>
  els.summaryReportDialog.close()
);
els.attendanceSummaryButton.addEventListener("click", () => {
  if (!isAttendanceDashboard() || state.isAttendanceSummaryLoading) return;
  els.attendanceSummaryDialog.showModal();
  loadAttendanceSummary();
});
els.closeAttendanceSummaryButton.addEventListener("click", () =>
  els.attendanceSummaryDialog.close()
);
els.attendanceSummaryDate.addEventListener("change", () => {
  if (els.attendanceSummaryDialog.open) loadAttendanceSummary();
});
els.tardinessSummaryButton.addEventListener("click", () => {
  renderTardinessSummary(filteredRows());
  els.tardinessSummaryDialog.showModal();
});
els.tardinessAreaFilter.addEventListener("change", () =>
  renderTardinessAreaDetails(state.tardinessSummaryRows)
);
els.absentEntryFilterBy.addEventListener("change", () => {
  els.absentEntryFilterValue.value = "__ALL__";
  renderAbsentEntryList(state.tardinessSummaryRows);
});
els.absentEntryFilterValue.addEventListener("change", () =>
  renderAbsentEntryList(state.tardinessSummaryRows)
);
els.closeTardinessSummaryButton.addEventListener("click", () =>
  els.tardinessSummaryDialog.close()
);
els.tardinessAddEntryButton.addEventListener("click", openTardinessEntryDialog);
els.tardinessEntryForm.addEventListener("submit", saveTardinessEntry);
els.tardinessEntryCloseButton.addEventListener("click", () =>
  els.tardinessEntryDialog.close()
);
els.tardinessEntryCancelButton.addEventListener("click", () =>
  els.tardinessEntryDialog.close()
);
els.tardinessEntryFields.addEventListener("input", (event) => {
  if (!(event.target instanceof HTMLInputElement)) return;
  const field = event.target.dataset.monitoringEntryField;
  if (!field) return;
  if (event.target.type !== "date") {
    event.target.value = event.target.value.toUpperCase();
  }
  if (field === "empcode") {
    scheduleTardinessEmployeeLookup(event.target.value);
  } else if (field === "label" && !isAbsentMonitoringDashboard()) {
    updateTardinessEntryLateRange();
  }
});
els.tardinessEntryFields.addEventListener("change", (event) => {
  if (
    event.target instanceof HTMLSelectElement &&
    event.target.dataset.monitoringEntryField
  ) {
    event.target.value = event.target.value.toUpperCase();
  }
});
els.sourceSelect.addEventListener("change", () => selectSource(els.sourceSelect.value));
els.sheetSelect.addEventListener("change", () => selectSheet(els.sheetSelect.value));
els.attendanceFromDate.addEventListener("change", () => {
  syncFormattedDatePicker(els.attendanceFromDate);
  renderTable();
});
els.attendanceToDate.addEventListener("change", () => {
  syncFormattedDatePicker(els.attendanceToDate);
  renderTable();
});
document.addEventListener("input", (event) => {
  if (!(event.target instanceof HTMLInputElement)) return;
  if (
    ["text", "search", "tel", "url"].includes(event.target.type) &&
    !event.target.readOnly &&
    event.target !== els.searchInput
  ) {
    const start = event.target.selectionStart;
    const end = event.target.selectionEnd;
    event.target.value = event.target.value.toUpperCase();
    if (typeof start === "number" && typeof end === "number") {
      event.target.setSelectionRange(start, end);
    }
  }
});
els.momWeekFilter.addEventListener("change", () => {
  state.momWeekFilterManuallySelected = true;
  renderTable();
});
els.momAddRowButton.addEventListener("click", addMomDraftRow);
els.momSaveRowsButton.addEventListener("click", saveMomDraftRows);
els.reportsFromDate.addEventListener("change", renderTable);
els.reportsToDate.addEventListener("change", renderTable);
els.sectionFilterSelect.addEventListener("change", renderTable);
els.activeMemberMonth.addEventListener("change", renderTable);
els.activeMemberYear.addEventListener("change", renderTable);
els.inactiveMemberMonth.addEventListener("change", renderTable);
els.inactiveMemberYear.addEventListener("change", renderTable);
els.dashboardNav.addEventListener("click", (event) => {
  if (!(event.target instanceof Element)) return;
  const button = event.target.closest("button[data-dashboard]");
  if (button) selectDashboardView(button.dataset.dashboard);
});
selectDashboardView("manning");
els.refreshButton.addEventListener("click", refreshSpreadsheet);
els.searchInput.addEventListener("input", () => {
  cancelScheduledSearchRender();
  state.searchRenderTimer = window.setTimeout(() => {
    state.searchRenderTimer = null;
    renderTable();
  }, 120);
});
els.silMonthSelect.addEventListener("change", renderTable);
els.silYearSelect.addEventListener("change", renderTable);
els.reportsSilMonthSelect.addEventListener("change", renderTable);
els.reportsSilYearSelect.addEventListener("change", renderTable);
els.silPrintButton.addEventListener("click", () => printSilReport());
els.silExcelButton.addEventListener("click", downloadSilExcel);
els.silPdfButton.addEventListener("click", () => printSilReport());
els.idrSummaryAreaFilter.addEventListener("change", renderIdrDashboardSummaries);
els.tableAddButton.addEventListener("click", () => openRowDialog());
els.idrSummaryButton.addEventListener("click", () => {
  if (!isIdrSheet()) return;
  renderIdrDashboardSummaries();
  renderIdrSummary(filteredRows());
  els.idrSummaryDialog.showModal();
});
els.closeIdrSummaryButton.addEventListener("click", () =>
  els.idrSummaryDialog.close()
);
els.mikaUploadButton.addEventListener("click", openMikaUploadDialog);
els.mikaUploadForm.addEventListener("submit", saveMikaUpload);
els.mikaUploadFile.addEventListener("change", updateMikaUploadPreview);
els.closeMikaUploadButton.addEventListener("click", closeMikaUploadDialog);
els.cancelMikaUploadButton.addEventListener("click", closeMikaUploadDialog);
els.rowForm.addEventListener("submit", saveRow);
els.rowFields.addEventListener("input", (event) => {
  if (
    event.target instanceof HTMLInputElement &&
    (
      event.target.dataset.field === "empcode" ||
      (isIdrSheet() && event.target.dataset.field === "emploc")
    )
  ) {
    event.target.value = event.target.value.toUpperCase();
    event.target.removeAttribute("aria-invalid");
    scheduleRowEmployeeLookup(event.target);
  }
});
els.rowFields.addEventListener("focusout", (event) => {
  const control = event.target;
  if (
    !(control instanceof HTMLInputElement) ||
    control.dataset.field !== "empcode" ||
    state.editingEmpCode !== null
  ) return;
  const value = control.value.trim();
  if (!duplicateEmployeeCodeExists(value)) return;
  showDuplicateEmployeeCodeNotice(control, value);
  clearDuplicateEmployeeCode(control);
});
document.querySelector("#cancelRowButton").addEventListener("click", () => els.rowDialog.close());
document.querySelector("#closeRowDialogButton").addEventListener("click", () => els.rowDialog.close());
document.querySelector("#closeRowEditDialogButton").addEventListener("click", () => els.rowDialog.close());
els.closeDetailsDrawerButton.addEventListener("click", () => els.detailsDrawer.close());
els.cancelDetailsEditButton.addEventListener("click", () => els.detailsDrawer.close());
els.saveDetailsEditButton.addEventListener("click", saveTardinessRow);
els.changePasswordButton.addEventListener("click", openChangePasswordDialog);
els.changePasswordForm.addEventListener("submit", changeOwnPassword);
els.closeChangePasswordButton.addEventListener("click", () =>
  els.changePasswordDialog.close()
);
els.cancelChangePasswordButton.addEventListener("click", () =>
  els.changePasswordDialog.close()
);
els.changePasswordDialog.addEventListener("close", applyPendingAppUpdate);
els.logoutButton.addEventListener("click", signOut);

window.MADAM_AUTH_READY.then(async (auth) => {
  if (!auth) return;
  state.user = auth.user;
  state.profile = auth.profile;
  els.connectionLabel.textContent = `Signed in: ${auth.profile.username}`;
  if (auth.profile.role === "master_admin") els.manageUsersLink.classList.remove("hidden");
  await loadAssignedDashboard();
}).catch((error) => {
  console.error("Dashboard initialization failed:", error);
  toast(error.message || "Could not load your dashboard.");
});

function getActiveSource() {
  return state.sources.find((source) =>
    source.category === state.activeCategory &&
    source.spreadsheetId === state.spreadsheetId
  );
}

function sourceOptionValue(source) {
  return JSON.stringify([source.category, source.spreadsheetId]);
}

function dashboardKey(category) {
  return String(category ?? "").trim().toLowerCase();
}

function updateDashboardNavigationAccess() {
  const isMasterAdmin = state.profile?.role === "master_admin";
  const assignedDashboards = new Set(
    state.sources.map((source) => dashboardKey(source.category)),
  );
  const visibleButtons = [];
  els.dashboardNav.querySelectorAll("button[data-dashboard]").forEach((button) => {
    const isAssigned = isMasterAdmin ||
      assignedDashboards.has(dashboardKey(button.dataset.dashboard));
    button.classList.toggle("hidden", !isAssigned);
    if (isAssigned) visibleButtons.push(button);
  });
  return visibleButtons;
}

function getMomDateColumnIndex() {
  return findMemberReportColumnIndex(state.headers, ["DATE/WEEK", "DATE"]);
}

function getMomEditableColumnIndexes() {
  const indexes = MOM_EDITABLE_HEADERS.map((header) =>
    findMemberReportColumnIndex(state.headers, [header])
  );
  return indexes.every((index) => index >= 0) ? indexes : null;
}

function isMomHeaderRow(row) {
  const labels = new Set((row || []).map((cell) => normalizeHeader(cell)));
  return MOM_EDITABLE_HEADERS.every((header) =>
    labels.has(normalizeHeader(header))
  );
}

function isMomCurrentMeetingMarkerRow(row) {
  if (isMomHeaderRow(row)) return true;
  const indexes = getMomEditableColumnIndexes();
  return Boolean(
    indexes &&
      String(row[indexes[0]] ?? "") === " " &&
      indexes.slice(1).every((index) => !String(row[index] ?? "").trim()),
  );
}

function getMomDateForRow(row, rowIndex, dateIndex) {
  const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
  const dateValue = String(row[dateIndex] ?? "").trim() ||
    rawRow[dateIndex];
  const date = parseDashboardDate(dateValue, rawRow[dateIndex]) ||
    parseMomDateFromWeekLabel(dateValue);
  return date ? date.toISOString().slice(0, 10) : "";
}

function getMomWeekNumberForRow(row, rowIndex, dateIndex) {
  const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
  const dateValue = String(row[dateIndex] ?? "").trim();
  const cellText = `${dateValue} ${typeof rawRow[dateIndex] === "string" ? rawRow[dateIndex] : ""}`;
  const match = /\bweek\s*0*(\d{1,2})\b/i.exec(cellText);
  return match ? Number(match[1]) : null;
}

function parseMomDateFromWeekLabel(value) {
  const text = String(value ?? "").trim();
  const match = /\b(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},?\s+\d{4}\b|\b\d{1,2}\s+(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4}\b|\b\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\b|\b\d{1,2}[/. -]\d{1,2}[/. -]\d{4}\b/i.exec(text);
  return match ? parseDashboardDate(match[0]) : null;
}

function updateMomWeekOptions() {
  if (dashboardKey(state.activeDashboard) !== "dashboard 1") return;
  const dateIndex = getMomDateColumnIndex();
  const selectedDate = els.momWeekFilter.value;
  const dates = new Map();
  if (dateIndex >= 0) {
    state.rows.forEach((row, index) => {
      if (
        state.momCurrentMeetingStartRowNumber &&
        state.rowNumbers[index] >= state.momCurrentMeetingStartRowNumber
      ) return;
      const date = getMomDateForRow(row, index, dateIndex);
      if (!date) return;
      const weekNumber = getMomWeekNumberForRow(row, index, dateIndex);
      const entry = dates.get(date);
      if (!entry) {
        dates.set(date, { date, weekNumber });
      } else if (entry.weekNumber === null && weekNumber !== null) {
        entry.weekNumber = weekNumber;
      }
    });
  }
  const weekEntries = [...dates.values()];
  const placeholder = document.createElement("option");
  placeholder.value = "";
  placeholder.textContent = weekEntries.length ? "All weeks" : "No weeks available";
  els.momWeekFilter.replaceChildren(placeholder);
  weekEntries.forEach(({ date, weekNumber }, index) => {
    const parsedDate = parseDashboardDate(date, date);
    const dateLabel = parsedDate
      ? formatDashboardDate(parsedDate)
      : date;
    const option = document.createElement("option");
    option.value = date;
    option.textContent = `WEEK ${String(weekNumber ?? index + 1).padStart(2, "0")} - ${dateLabel}`;
    els.momWeekFilter.appendChild(option);
  });
  els.momWeekFilter.disabled = !weekEntries.length;
  const keepSelection = state.momWeekFilterManuallySelected &&
    (!selectedDate || dates.has(selectedDate));
  const latestDate = weekEntries.reduce(
    (latest, entry) => entry.date > latest ? entry.date : latest,
    "",
  );
  els.momWeekFilter.value = keepSelection
    ? selectedDate
    : latestDate;
  if (!keepSelection) state.momWeekFilterManuallySelected = false;
}

function dashboardTitle(dashboard) {
  return BUILT_IN_DASHBOARD_TITLES[dashboard] ||
    dashboard;
}

function isDataDashboard(dashboard) {
  return dashboard === "manning" || dashboard === "masterlist" ||
    dashboard === "leave monitoring" ||
    state.sources.some((source) => dashboardKey(source.category) === dashboard);
}

function selectDashboardView(dashboard) {
  cancelScheduledSearchRender();
  const title = dashboardTitle(dashboard);
  if (!title) return;
  if (
    state.profile &&
    state.profile.role !== "master_admin" &&
    !state.sources.some((source) =>
      dashboardKey(source.category) === dashboardKey(dashboard)
    )
  ) return;

  if (dashboard !== state.activeDashboard) {
    state.dataLoadId += 1;
    finishTableProgress(false);
  }
  state.activeDashboard = dashboard;
  updateDashboardView(dashboard);
  if (!isDataDashboard(dashboard)) return;

  const dashboardSources = state.sources.filter((item) =>
    dashboardKey(item.category) === dashboard
  );
  if (!dashboardSources.length) {
    state.activeCategory = "";
    state.spreadsheetId = "";
    state.sheetName = "";
    renderSourceOptions();
    setSelectPlaceholder(els.sheetSelect, "No dashboard assigned");
    clearTableData();
    showEmptyState(
      `${title} dashboard not assigned`,
      `Ask your master administrator to assign the ${title} dashboard to your account.`,
    );
    return;
  }
  const activeSource = getActiveSource();
  const requestedSilSource = dashboard === "sil"
    ? dashboardSources.find((item) =>
      normalizeHeader(item.spreadsheetName) === normalizeHeader(SIL_SPREADSHEET_NAME)
    )
    : null;
  const source = requestedSilSource || (activeSource &&
      dashboardKey(activeSource.category) === dashboard
    ? activeSource
    : dashboardSources[0]);
  if (source !== activeSource) selectSource(sourceOptionValue(source));
  else renderSourceOptions();
}

function updateDashboardView(dashboard) {
  if (state.manningSectionSummaryOpen) {
    state.manningSectionSummaryOpen = false;
    state.manningSummaryLoadToken += 1;
    document.body.classList.remove("manning-summary-open");
    els.manningSectionSummaryPage.classList.add("hidden");
  }
  const showsData = isDataDashboard(dashboard);
  const title = dashboardTitle(dashboard);
  els.dashboardTitle.textContent = title;
  const isAttendance = dashboard === "attendance";
  const isMomDashboard = dashboardKey(dashboard) === "dashboard 1";
  els.momWeekFilterLabel.classList.toggle("hidden", !isMomDashboard);
  els.attendanceFromDateLabel.classList.toggle("hidden", !isAttendance);
  els.attendanceToDateLabel.classList.toggle("hidden", !isAttendance);
  updateReportsDateFilterVisibility();
  updateMemberReportVisibility();
  updateDashboardStats();
  els.manningDashboardView.classList.toggle("hidden", !showsData);
  els.comingSoonView.classList.toggle("hidden", showsData);
  els.comingSoonTitle.textContent = title;
  document.querySelectorAll("[data-dashboard]").forEach((item) => {
    const isActive = item.dataset.dashboard === dashboard;
    item.classList.toggle("active", isActive);
    if (isActive) item.setAttribute("aria-current", "page");
    else item.removeAttribute("aria-current");
  });
}

function updateCrudControls() {
  const canEdit = canEditManningRows();
  const canAddMasterlist = isMasterlistTemplateSheet();
  const canAddIdr = isIdrSheet();
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  const isManningTable = isManningSheet();
  const canShowManningSectionSummary = state.activeDashboard === "manning";
  const isMom = dashboardKey(state.activeDashboard) === "dashboard 1";
  const hasMomColumns = isMom && getMomEditableColumnIndexes();
  const canAddRow = canEdit || canAddMasterlist || canAddIdr;
  const usesSummaryToolbar = canAddMasterlist || isManningTable || canAddIdr ||
    isLeaveMonitoring;
  els.tableToolbar.classList.toggle(
    "summary-toolbar-layout",
    usesSummaryToolbar,
  );
  els.tableToolbarActions.classList.toggle(
    "single-summary-toolbar-action",
    isManningTable,
  );
  if (usesSummaryToolbar) {
    els.summaryToolbarLeft.appendChild(els.statsGrid);
  } else if (els.statsGrid.parentElement === els.summaryToolbarLeft) {
    els.statsGridAnchor.parentElement.insertBefore(
      els.statsGrid,
      els.statsGridAnchor.nextSibling,
    );
  }
  els.tableAddButton.classList.toggle("hidden", !canAddRow);
  els.tableAddButton.textContent = isLeaveMonitoringSheet()
    ? "ADD LEAVE ENTRY"
    : canAddMasterlist || canAddIdr
    ? "ADD NEW ENTRY"
    : "+ Add row";
  els.tableAddButton.disabled = !canAddRow || !state.headers.length || state.openingRow;
  els.idrSummaryButton.classList.toggle("hidden", !canAddIdr);
  els.mikaUploadButton.classList.toggle("hidden", !canAddMasterlist);
  els.mikaUploadButton.disabled =
    !canAddMasterlist || !state.headers.length || state.readingMikaUpload ||
    state.savingMikaUpload;
  els.masterlistSummaryButton.classList.toggle("hidden", !canAddMasterlist);
  els.masterlistSummaryButton.disabled = !canAddMasterlist || !state.headers.length;
  els.masterlistAttritionButton.classList.toggle("hidden", !canAddMasterlist);
  els.masterlistAttritionButton.disabled = !canAddMasterlist || !state.headers.length;
  els.leaveSummaryButton.classList.toggle("hidden", !isLeaveMonitoring);
  els.leaveSummaryButton.disabled = !isLeaveMonitoring || !state.headers.length;
  els.manningSectionSummaryTopButton.classList.toggle(
    "hidden",
    !canShowManningSectionSummary,
  );
  els.manningSectionSummaryTopButton.disabled = !canShowManningSectionSummary;
  els.readOnlyNotice.classList.toggle(
    "hidden",
    canAddRow || isAttendanceDashboard() || isMom ||
      isTardinessSummaryDashboard(),
  );
  els.momCurrentMeetingSection.classList.toggle(
    "hidden",
    !isMom || !hasMomColumns,
  );
  els.momAddRowButton.disabled = !isMom || !getMomEditableColumnIndexes() ||
    state.savingMomRows || state.savingMomCells > 0 ||
    state.momDraftRows.length >= 100;
  updateMomSaveButton();
}

function renderSourceOptions() {
  els.sourceSelect.innerHTML = "";
  const sources = state.sources.filter((source) =>
    dashboardKey(source.category) === state.activeDashboard
  );
  if (!sources.length) {
    setSelectPlaceholder(els.sourceSelect, "No spreadsheets assigned");
    updateRefreshButton();
    return;
  }

  const nameCounts = new Map();
  sources.forEach((source) => {
    const name = source.spreadsheetName || source.spreadsheetId;
    nameCounts.set(name, (nameCounts.get(name) || 0) + 1);
  });
  sources.forEach((source) => {
    const option = document.createElement("option");
    option.value = sourceOptionValue(source);
    const name = source.spreadsheetName || source.spreadsheetId;
    option.textContent = nameCounts.get(name) > 1
      ? `${name} (${source.spreadsheetId.slice(-6)})`
      : name;
    els.sourceSelect.appendChild(option);
  });
  els.sourceSelect.disabled = false;
  const activeSource = getActiveSource();
  els.sourceSelect.value = activeSource
    ? sourceOptionValue(activeSource)
    : sourceOptionValue(sources[0]);
  updateRefreshButton();
}

async function loadAssignedDashboard() {
  const { data, error } = await window.madamSupabase
    .from("user_dashboards")
    .select("category, spreadsheet_id, spreadsheet_name, sheet_name, allowed_sheets, created_at")
    .eq("user_id", state.user.id)
    .order("category")
    .order("created_at")
    .order("spreadsheet_name");
  if (error) throw error;
  if (!data?.length) {
    updateDashboardNavigationAccess();
    els.connectionLabel.textContent = "No dashboard assigned";
    setSelectPlaceholder(els.sourceSelect, "No dashboard assigned");
    setSelectPlaceholder(els.sheetSelect, "No dashboard assigned");
    showEmptyState("No dashboard assigned", "Ask your master administrator to assign a dashboard to your account.");
    updateRefreshButton();
    return;
  }

  state.sources = data.map((source) => ({
    category: source.category,
    spreadsheetId: source.spreadsheet_id,
    spreadsheetName: source.spreadsheet_name || source.spreadsheet_id,
    sheetName: source.sheet_name,
    allowedSheets: Array.isArray(source.allowed_sheets) && source.allowed_sheets.length
      ? source.allowed_sheets
      : [source.sheet_name]
  }));
  const visibleDashboardButtons = updateDashboardNavigationAccess();
  const initialDashboard = state.profile.role === "master_admin"
    ? state.activeDashboard
    : visibleDashboardButtons[0]?.dataset.dashboard ||
      dashboardKey(state.sources[0].category);
  selectDashboardView(initialDashboard);
}

async function selectSource(sourceKey) {
  cancelScheduledSearchRender();
  const source = state.sources.find((item) =>
    sourceOptionValue(item) === sourceKey
  );
  if (!source) return;
  const dataLoadId = ++state.dataLoadId;
  const dashboard = dashboardKey(source.category);
  state.activeDashboard = dashboard;
  updateDashboardView(dashboard);
  state.activeCategory = source.category;
  state.spreadsheetId = source.spreadsheetId;
  state.sheetName = source.sheetName || "";
  renderSourceOptions();
  updateCrudControls();
  startTableProgress();
  const loaded = await loadSpreadsheet(state.spreadsheetId, dataLoadId);
  if (dataLoadId === state.dataLoadId) finishTableProgress(loaded);
}

async function refreshSpreadsheet() {
  cancelScheduledSearchRender();
  if (state.isRefreshing || state.savingMomRows || state.savingMomCells) return;
  const source = getActiveSource();
  if (!source) return;

  const dataLoadId = ++state.dataLoadId;
  state.isRefreshing = true;
  els.refreshButton.disabled = true;
  els.refreshButtonLabel.textContent = "Refreshing...";
  startTableProgress();
  let refreshed = false;
  try {
    refreshed = !state.sheetName || !state.sheets.some((sheet) => sheet.properties.title === state.sheetName)
      ? await loadSpreadsheet(state.spreadsheetId, dataLoadId)
      : await loadSheetData(dataLoadId);
  } finally {
    if (dataLoadId === state.dataLoadId) finishTableProgress(refreshed);
    state.isRefreshing = false;
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

async function api(action, payload = {}) {
  if (!window.madamSupabase) throw new Error("The authenticated connection is unavailable.");
  const { data, error } = await window.madamSupabase.functions.invoke("user-sheets", {
    body: {
      action,
      category: state.activeCategory,
      spreadsheetId: state.spreadsheetId,
      ...payload
    }
  });
  if (error) {
    if (error.context instanceof Response) {
      const responseBody = await error.context.clone().json().catch(() => null);
      if (typeof responseBody?.error === "string") throw new Error(responseBody.error);
    }
    throw new Error(error.message || "The spreadsheet request failed.");
  }
  if (data?.error) throw new Error(data.error);
  return data;
}

async function loadSpreadsheet(id, dataLoadId = ++state.dataLoadId) {
  if (!id) return false;
  state.spreadsheetId = id;
  setSelectPlaceholder(els.sheetSelect, "Loading sheets...");
  clearTableData();
  try {
    const data = await api("metadata");
    if (dataLoadId !== state.dataLoadId) return false;
    const activeSource = getActiveSource();
    const allowedSheets = new Set(activeSource?.allowedSheets || []);
    state.sheets = (data.sheets || []).filter((sheet) =>
      allowedSheets.has(sheet.properties?.title)
    );
    const visibleSheets = state.sheets.filter((sheet) =>
      !(
        isReportsMasterlistSource() &&
        normalizeHeader(sheet.properties?.title) ===
          normalizeHeader(MEMBER_REPORT_SEPARATED_SHEET_NAME)
      )
    );
    els.connectionLabel.textContent = `Connected: ${state.profile.username}`;
    document.querySelector(".status-dot").classList.add("online");
    els.sheetSelect.innerHTML = "";
    if (
      isSilMasterlistSource() &&
      !state.sheets.some((sheet) =>
        normalizeHeader(sheet.properties.title) === normalizeHeader(SIL_SHEET_NAME)
      )
    ) {
      setSelectPlaceholder(els.sheetSelect, "Requested SIL tab not assigned");
      showEmptyState(
        "SIL tab not assigned",
        `Ask your master administrator to include "${SIL_SHEET_NAME}" in this dashboard assignment.`,
      );
      return false;
    }
    if (!visibleSheets.length) {
      setSelectPlaceholder(els.sheetSelect, "No configured tabs found");
      showEmptyState("No configured tabs found", "None of the tab names configured for this dashboard are available in the spreadsheet. Ask your administrator to update the assignment.");
      return false;
    }

    visibleSheets.forEach((sheet) => {
      const option = document.createElement("option");
      option.value = sheet.properties.title;
      option.textContent = sheet.properties.title;
      els.sheetSelect.appendChild(option);
    });
    els.sheetSelect.disabled = false;
    const savedName = state.sheetName;
    const preferredName = isSilMasterlistSource() ? SIL_SHEET_NAME : savedName;
    const matchingName = visibleSheets.find((sheet) =>
      normalizeHeader(sheet.properties.title) === normalizeHeader(preferredName)
    ) || visibleSheets.find((sheet) =>
      sheet.properties.title.toLowerCase() === savedName.toLowerCase()
    );
    els.sheetSelect.value = matchingName?.properties.title || visibleSheets[0]?.properties.title || "";
    return await selectSheet(els.sheetSelect.value, dataLoadId);
  } catch (error) {
    if (dataLoadId !== state.dataLoadId) return false;
    setSelectPlaceholder(els.sheetSelect, "Could not load sheets");
    els.connectionLabel.textContent = "Dashboard unavailable";
    document.querySelector(".status-dot").classList.remove("online");
    const message = error.message || "Could not load sheets from this spreadsheet";
    showEmptyState("Could not load sheets", message);
    toast(message);
    return false;
  }
}

async function selectSheet(name, dataLoadId) {
  cancelScheduledSearchRender();
  if (!name) return false;
  const ownsProgress = dataLoadId === undefined;
  if (ownsProgress) {
    dataLoadId = ++state.dataLoadId;
    startTableProgress();
  }
  if (state.sheetName !== name) {
    state.momDraftRows = [];
    if (isAttendanceDashboard()) {
      els.attendanceFromDate.value = "";
      els.attendanceToDate.value = "";
      syncFormattedDatePicker(els.attendanceFromDate);
      syncFormattedDatePicker(els.attendanceToDate);
    }
  }
  state.sheetName = name;
  updateReportsDateFilterVisibility();
  updateMemberReportVisibility();
  updateCrudControls();
  els.searchInput.disabled = false;
  const loaded = await loadSheetData(dataLoadId);
  if (ownsProgress && dataLoadId === state.dataLoadId) {
    finishTableProgress(loaded);
  }
  return loaded;
}

async function loadSheetData(dataLoadId = state.dataLoadId) {
  if (!state.spreadsheetId || !state.sheetName) return false;
  try {
    if (isMasterlistTemplateSheet()) {
      const now = new Date();
      const today = [
        now.getFullYear(),
        String(now.getMonth() + 1).padStart(2, "0"),
        String(now.getDate()).padStart(2, "0"),
      ].join("-");
      await api("masterlistRegularize", { sheetName: state.sheetName, today });
      if (dataLoadId !== state.dataLoadId) return false;
    }
    if (dashboardKey(state.activeDashboard) === "dashboard 1") {
      const now = new Date();
      const today = [
        now.getFullYear(),
        String(now.getMonth() + 1).padStart(2, "0"),
        String(now.getDate()).padStart(2, "0"),
      ].join("-");
      await api("momAdvance", { sheetName: state.sheetName, today });
      if (dataLoadId !== state.dataLoadId) return false;
    }
    const [data, dropdownData] = await Promise.all([
      api("values", { sheetName: state.sheetName }),
      api("dropdownOptions", { sheetName: state.sheetName }),
    ]);
    if (dataLoadId !== state.dataLoadId) return false;
    state.dashboardDropdownOptions = dropdownData.options || {};
    state.dashboardHiddenDropdownOptions = dropdownData.hiddenOptions || {};
    syncDashboardDropdownControls();
    const values = data.values || [];
    state.displayRows = values;
    state.rawRows = Array.isArray(data.rawValues) ? data.rawValues : values;
    const statusCounts = data.masterlistStatusCounts;
    state.masterlistStatusCounts =
      statusCounts &&
        Number.isInteger(statusCounts.active) &&
        Number.isInteger(statusCounts.inactive)
        ? { active: statusCounts.active, inactive: statusCounts.inactive }
        : null;
    state.headerRowNumber = detectHeaderRow(values);
    state.headers = state.headerRowNumber
      ? (values[state.headerRowNumber - 1] || []).map((header) => String(header ?? "").trim())
      : [];
    while (state.headers.length && !state.headers[state.headers.length - 1]) state.headers.pop();
    const attendanceSubheaderRowNumber = isAttendanceGroupedDateSheet()
      ? getAttendanceDateSubheaderRowNumber()
      : -1;
    const isCustomPlantillaDataSheet = isManningAttendanceRelieverSheet() ||
      isManningCrossTrainingSheet();
    const plantillaEmpCodeIndex = isCustomPlantillaDataSheet
      ? state.headers.findIndex((header) => normalizeHeader(header) === "empcode")
      : -1;
    state.rows = [];
    state.rowNumbers = [];
    state.momCurrentMeetingStartRowNumber = null;
    const isMom = dashboardKey(state.activeDashboard) === "dashboard 1";
    if (isMom && !state.momDraftRows.length) {
      state.momDraftRows = [createMomDraftRow()];
    } else if (!isMom) {
      state.momDraftRows = [];
    }
    if (state.headerRowNumber) {
      values.slice(state.headerRowNumber).forEach((row, index) => {
        const rowNumber = state.headerRowNumber + index + 1;
        if (isIdrSheet() && rowNumber === 9) return;
        if (rowNumber === attendanceSubheaderRowNumber) return;
        if (isMom && isMomCurrentMeetingMarkerRow(row)) {
          state.momCurrentMeetingStartRowNumber = rowNumber;
          return;
        }
        const rowHasData = isCustomPlantillaDataSheet &&
            plantillaEmpCodeIndex >= 0
          ? Boolean(String(row[plantillaEmpCodeIndex] ?? "").trim())
          : row.some((cell) => String(cell ?? "").trim());
        if (rowHasData) {
          state.rows.push(row);
          state.rowNumbers.push(rowNumber);
        }
      });
    }
    state.rowIndexByReference = new Map(
      state.rows.map((row, index) => [row, index]),
    );
    await loadManningReferenceEmployees(dataLoadId);
    if (dataLoadId !== state.dataLoadId) return false;
    updateMomWeekOptions();
    await loadMemberReportSeparatedSheet(dataLoadId);
    if (dataLoadId !== state.dataLoadId) return false;
    await loadReportsClientRequiredByArea(dataLoadId);
    if (dataLoadId !== state.dataLoadId) return false;
    updateSectionFilterOptions();
    updateSilYearOptions();
    updateAttendanceDateDefaults();
    const dataWarnings = [];
    if (isEmployeeSummarySheet() || isSilMasterlistSheet() || isAttendanceDashboard()) {
      const missingHeaders = isSilMasterlistSheet()
        ? getSilColumns().filter((column) => column.index < 0).map((column) => column.label)
        : isAttendanceDashboard()
        ? getAttendanceMasterlistColumns().filter((column) => column.index < 0).map((column) => column.label)
        : isMasterlistDashboard()
        ? getMasterlistColumns().filter((column) => column.index < 0).map((column) => column.label)
        : EMPLOYEE_SUMMARY_HEADERS.filter((header) => !state.headers.some((item) => normalizeHeader(item) === normalizeHeader(header)));
      if (missingHeaders.length) {
        const sheetLabel = isSilMasterlistSheet()
          ? "SIL sheet"
          : isAttendanceDashboard()
          ? "Attendance masterlist"
          : isMasterlistDashboard()
          ? "Masterlist sheet"
          : isConsolidatedSheet()
          ? "Consolidated sheet"
          : "Manning sheet";
        dataWarnings.push(`${sheetLabel} is missing columns: ${missingHeaders.join(", ")}`);
      }
    }
    if (isMasterlistDashboard() && !state.masterlistStatusCounts) {
      dataWarnings.push('Could not calculate active/inactive totals from "MASTERLIST TEMPLATE"!AQ6:AQ.');
    }
    if (isReportsMainFileReportSheet() && !getReportsDateColumns().length) {
      dataWarnings.push("The REPORT tab has no date headers in columns G:NN, so the From/To filters cannot filter date columns.");
    }
    if (state.manningReferenceIncompleteCodes.length) {
      const count = state.manningReferenceIncompleteCodes.length;
      dataWarnings.push(
        `${count} employee code${count === 1 ? "" : "s"} ${
          count === 1 ? "still has" : "still have"
        } blank AREA or POSITION data after checking the ATTENDANCE CROSS TRAINING row and MANNING reference.`,
      );
    }
    if (dataWarnings.length) toast(dataWarnings.join(" "));
    renderTable();
    els.connectionLabel.textContent = `Connected: ${state.profile.username}`;
    document.querySelector(".status-dot").classList.add("online");
    els.lastUpdated.textContent = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
    return true;
  } catch (error) {
    if (dataLoadId !== state.dataLoadId) return false;
    toast(error.message || "Could not load spreadsheet data");
    return false;
  }
}

async function loadManningReferenceEmployees(dataLoadId) {
  state.manningReferenceEmployees = new Map();
  state.manningReferenceIncompleteCodes = [];
  state.manningReferenceAreaOptions = [];
  state.manningReferencePositionOptions = [];
  const isCrossTraining = isManningCrossTrainingSheet();
  const isAttendanceReliever = isManningAttendanceRelieverSheet();
  if (!isCrossTraining && !isAttendanceReliever) return;

  const referenceSource = getManningReferenceSource();
  const referenceSheetName = referenceSource?.allowedSheets.find((name) =>
    ["manning", "manningsheet"].includes(normalizeHeader(name))
  );
  if (!referenceSource || !referenceSheetName) {
    throw new Error(
      'The MANNING reference spreadsheet "FG / FGSANDOVAL / TRANSPORT" is not assigned with its MANNING tab.',
    );
  }
  const data = await api("values", {
    spreadsheetId: referenceSource.spreadsheetId,
    sheetName: referenceSheetName,
  });
  if (dataLoadId !== state.dataLoadId) return;
  const values = Array.isArray(data.values) ? data.values : [];
  const headerRowNumber = detectHeaderRow(values);
  if (!headerRowNumber) {
    throw new Error("Could not find the header row in the MANNING reference sheet.");
  }
  const headers = values[headerRowNumber - 1] || [];
  const findColumnIndex = (aliases, label) => {
    const aliasSet = new Set(aliases.map(normalizeHeader));
    const matches = headers.flatMap((header, index) =>
      aliasSet.has(normalizeHeader(header)) ? [index] : []
    );
    if (matches.length !== 1) {
      throw new Error(
        `The MANNING reference sheet must contain exactly one ${label} column.`,
      );
    }
    return matches[0];
  };
  const empCodeIndex = findColumnIndex(
    ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
    "EMPCODE",
  );
  const areaIndex = findColumnIndex(
    ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
    "AREA ASSIGNMENT/SECTION",
  );
  const positionIndex = findColumnIndex(["POSITION"], "POSITION");
  const areas = new Map();
  const positions = new Map();
  values.slice(headerRowNumber).forEach((row) => {
    const empCode = String(row[empCodeIndex] ?? "").trim().toUpperCase();
    if (!empCode) return;
    if (state.manningReferenceEmployees.has(empCode)) {
      throw new Error(
        `Employee code "${empCode}" appears more than once in the MANNING reference sheet.`,
      );
    }
    const area = String(row[areaIndex] ?? "").trim();
    const position = String(row[positionIndex] ?? "").trim();
    state.manningReferenceEmployees.set(empCode, { area, position });
    if (area && !areas.has(area.toUpperCase())) areas.set(area.toUpperCase(), area);
    if (position && !positions.has(position.toUpperCase())) {
      positions.set(position.toUpperCase(), position);
    }
  });
  state.manningReferenceAreaOptions = [...areas.values()];
  state.manningReferencePositionOptions = [...positions.values()];

  if (isAttendanceReliever) return;

  const targetEmpCodeIndexes = state.headers.flatMap((header, index) =>
    ["empcode", "employeecode"].includes(normalizeHeader(header))
      ? [index]
      : []
  );
  if (targetEmpCodeIndexes.length !== 1) {
    throw new Error(
      "The ATTENDANCE CROSS TRAINING tab must contain exactly one EMPCODE column.",
    );
  }
  const targetEmpCodeIndex = targetEmpCodeIndexes[0];
  const targetAreaIndex = getAreaAssignmentColumnIndexFor(state.headers);
  const targetPositionIndex = state.headers.findIndex((header) =>
    normalizeHeader(header) === "position"
  );
  state.manningReferenceIncompleteCodes = [
    ...new Set(
      state.rows
        .filter((row) => {
          const empCode = String(row[targetEmpCodeIndex] ?? "")
            .trim()
            .toUpperCase();
          if (!empCode) return false;
          return (
            !getDisplayedCrossTrainingFieldValue(
              row,
              targetAreaIndex,
              "areaassignmentsection",
            ).trim() ||
            !getDisplayedCrossTrainingFieldValue(
              row,
              targetPositionIndex,
              "position",
            ).trim()
          );
        })
        .map((row) =>
          String(row[targetEmpCodeIndex] ?? "").trim().toUpperCase()
        )
    ),
  ];
}

async function loadMemberReportSeparatedSheet(dataLoadId = state.dataLoadId) {
  state.memberReportSeparatedTable = null;
  state.memberReportNotice = "";
  if (
    !isReportsMasterlistMemberSheet() &&
    !(
      (state.masterlistSummaryOpen || state.masterlistAttritionOpen) &&
      isMasterlistTemplateSheet()
    )
  ) return;

  const separatedSheet = state.sheets.find((sheet) =>
    normalizeHeader(sheet.properties?.title) ===
      normalizeHeader(MEMBER_REPORT_SEPARATED_SHEET_NAME)
  );
  if (!separatedSheet) {
    state.memberReportNotice = isMasterlistTemplateSheet()
      ? 'The "SEPARATED*" tab is not available in this spreadsheet; inactive members will show "Reason not found".'
      : 'Add the "SEPARATED*" tab to this REPORTS dashboard assignment to show separation reasons.';
    return;
  }

  try {
    const data = await api("values", {
      sheetName: separatedSheet.properties.title,
    });
    if (dataLoadId !== state.dataLoadId) return;
    const values = Array.isArray(data.values) ? data.values : [];
    const headerRowNumber = detectHeaderRow(values);
    if (!headerRowNumber) {
      state.memberReportNotice =
        'Could not find headers on the "SEPARATED*" tab.';
      return;
    }

    const headers = (values[headerRowNumber - 1] || []).map((header) =>
      String(header ?? "").trim()
    );
    while (headers.length && !headers[headers.length - 1]) headers.pop();
    const rows = values.slice(headerRowNumber).filter((row) =>
      row.some((cell) => String(cell ?? "").trim())
    );
    state.memberReportSeparatedTable = { headers, rows };
  } catch (error) {
    if (dataLoadId !== state.dataLoadId) return;
    state.memberReportNotice =
      `Could not load the "SEPARATED*" tab. ${error.message || "Check that the tab is available to this dashboard."}`;
  }
}

async function loadReportsClientRequiredByArea(dataLoadId = state.dataLoadId) {
  state.reportsClientRequiredByArea = new Map();
  state.reportsClientRequiredNotice = "";
  if (!isReportsMainFileReportSheet()) return;

  const summarySheet = state.sheets.find((sheet) =>
    ["summary", "summarysheet"].includes(
      normalizeHeader(sheet.properties?.title),
    )
  );
  if (!summarySheet) {
    state.reportsClientRequiredNotice =
      'The "SUMMARY" tab is not assigned to this REPORTS dashboard.';
    return;
  }

  try {
    const data = await api("values", {
      sheetName: summarySheet.properties.title,
    });
    if (dataLoadId !== state.dataLoadId) return;
    const values = Array.isArray(data.values) ? data.values : [];
    const headerRowNumber = detectHeaderRow(values);
    if (!headerRowNumber) {
      state.reportsClientRequiredNotice =
        'Could not find headers on the "SUMMARY" tab.';
      return;
    }

    const headers = (values[headerRowNumber - 1] || []).map((header) =>
      String(header ?? "").trim()
    );
    const areaIndex = getAreaAssignmentColumnIndexFor(headers);
    const clientRequiredIndex = findMemberReportColumnIndex(headers, [
      "CLIENT REQUIRED",
      "CLIENT REQUIREMENT",
      "CLIENT REQ",
      "CLIENT REQUIRED PER AREA ASSIGNMENT/SECTION",
      "CLIENT REQUIRED PER AREA",
    ]);
    if (areaIndex < 0 || clientRequiredIndex < 0) {
      state.reportsClientRequiredNotice = areaIndex < 0
        ? 'The "SUMMARY" tab needs an AREA ASSIGNMENT/SECTION column.'
        : 'The "SUMMARY" tab needs a CLIENT REQUIRED column.';
      return;
    }

    const conflictingAreaKeys = new Set();
    const conflictingAreas = [];
    values.slice(headerRowNumber).forEach((row) => {
      const key = normalizeAreaAssignment(row[areaIndex]);
      const clientRequired = String(row[clientRequiredIndex] ?? "").trim();
      if (!key || !clientRequired || conflictingAreaKeys.has(key)) return;
      if (!state.reportsClientRequiredByArea.has(key)) {
        state.reportsClientRequiredByArea.set(key, clientRequired);
      } else if (state.reportsClientRequiredByArea.get(key) !== clientRequired) {
        state.reportsClientRequiredByArea.delete(key);
        conflictingAreaKeys.add(key);
        conflictingAreas.push(String(row[areaIndex] ?? "").trim());
      }
    });
    if (conflictingAreas.length) {
      const listedAreas = conflictingAreas.slice(0, 5).join(", ");
      const additionalCount = conflictingAreas.length - 5;
      state.reportsClientRequiredNotice =
        `Conflicting CLIENT REQUIRED values were found on the SUMMARY tab for: ${listedAreas}${
          additionalCount > 0 ? ` and ${additionalCount} more` : ""
        }. These values are not shown.`;
    }
  } catch (error) {
    if (dataLoadId !== state.dataLoadId) return;
    state.reportsClientRequiredNotice =
      `Could not load client requirements from the "SUMMARY" tab. ${error.message || "Check the tab assignment and try again."}`;
  }
}

function startTableProgress() {
  clearInterval(state.tableProgressTimer);
  clearTimeout(state.tableProgressHideTimer);
  state.tableProgress = 0;
  updateTableProgress();
  els.tableLoading.classList.remove("hidden");
  state.tableProgressTimer = window.setInterval(() => {
    state.tableProgress = Math.min(90, state.tableProgress + 2);
    updateTableProgress();
  }, 180);
}

function finishTableProgress(success) {
  clearInterval(state.tableProgressTimer);
  state.tableProgressTimer = null;
  if (!success) {
    els.tableLoading.classList.add("hidden");
    state.tableProgress = 0;
    updateTableProgress();
    return;
  }

  state.tableProgress = 100;
  updateTableProgress();
  state.tableProgressHideTimer = window.setTimeout(() => {
    els.tableLoading.classList.add("hidden");
    state.tableProgress = 0;
    updateTableProgress();
    state.tableProgressHideTimer = null;
  }, 400);
}

function updateTableProgress() {
  const progress = state.tableProgress;
  els.tableProgressPercent.textContent = `${progress}%`;
  els.tableProgressBar.firstElementChild.style.width = `${progress}%`;
  els.tableProgressBar.setAttribute("aria-valuenow", String(progress));
}

function setSelectPlaceholder(select, text) {
  select.innerHTML = "";
  const option = document.createElement("option");
  option.value = "";
  option.textContent = text;
  option.selected = true;
  select.appendChild(option);
  select.disabled = true;
}

function showEmptyState(title, message) {
  els.emptyState.querySelector("h2").textContent = title;
  els.emptyState.querySelector("p").textContent = message;
  els.emptyState.classList.remove("hidden");
}

function clearTableData() {
  els.emptyState.classList.add("hidden");
  state.headerRowNumber = 0;
  state.headers = [];
  state.rows = [];
  state.rowIndexByReference = new Map();
  state.rawRows = [];
  state.displayRows = [];
  state.masterlistStatusCounts = null;
  state.rowNumbers = [];
  state.memberReportSeparatedTable = null;
  state.memberReportNotice = "";
  state.masterlistSummaryOpen = false;
  state.masterlistAttritionOpen = false;
  state.reportsClientRequiredByArea = new Map();
  state.reportsClientRequiredNotice = "";
  state.momCurrentMeetingStartRowNumber = null;
  state.momDraftRows = [];
  els.tableHead.innerHTML = "";
  els.tableBody.innerHTML = "";
  els.momCurrentMeetingHead.replaceChildren();
  els.momCurrentMeetingBody.replaceChildren();
  els.summaryReportHead.replaceChildren();
  els.summaryReportBody.replaceChildren();
  els.summaryReportLegend.replaceChildren();
  els.summaryReportNotice.textContent = "";
  els.summaryReportNotice.classList.add("hidden");
  const isSummaryReport = isReportsMainFileReportSheet();
  els.tableSearchWrap.classList.toggle("hidden", isSummaryReport);
  els.summaryReportButton.classList.toggle("hidden", !isSummaryReport);
  els.tableCard.classList.toggle("reports-summary-table-card", isSummaryReport);
  els.activeMemberTotalHC.textContent = "0";
  els.inactiveMemberTotalHC.textContent = "0";
  els.activeMemberReportBody.replaceChildren();
  els.inactiveMemberReportBody.replaceChildren();
  updateMemberReportVisibility();
  updateSectionFilterOptions();
  updateDashboardStats([]);
  els.lastUpdated.textContent = "—";
  els.searchInput.disabled = true;
  updateCrudControls();
  updateRefreshButton();
}

function updateRefreshButton() {
  els.refreshButton.disabled = state.isRefreshing || state.savingMomRows ||
    state.savingMomCells > 0 || state.savingTardinessEntry ||
    !getActiveSource();
  els.refreshButtonLabel.textContent = state.isRefreshing ? "Refreshing..." : "Refresh";
}

async function checkForAppAssetUpdates() {
  if (
    !navigator.onLine ||
    state.checkingAppAssets ||
    Date.now() - state.lastAppAssetCheckAt < 60 * 1000
  ) return;
  state.checkingAppAssets = true;
  try {
    const assetRevisions = await Promise.all(APP_UPDATE_ASSETS.map(async (asset) => {
      const url = new URL(asset, window.location.href);
      const response = await fetch(url, { method: "HEAD", cache: "no-store" });
      if (!response.ok) throw new Error(`Update check failed for ${url.pathname}: HTTP ${response.status}`);
      return [
        url.pathname + url.search,
        response.headers.get("etag") || "",
        response.headers.get("last-modified") || "",
        response.headers.get("content-length") || ""
      ].join(":");
    }));
    state.lastAppAssetCheckAt = Date.now();
    const revision = assetRevisions.join("|");
    const previousRevision = localStorage.getItem(STORAGE.appRevision);
    localStorage.setItem(STORAGE.appRevision, revision);
    if (previousRevision && previousRevision !== revision) reloadForAppUpdate();
  } catch (error) {
    console.error("App asset update check failed:", error);
  } finally {
    state.checkingAppAssets = false;
  }
}

function reloadForAppUpdate() {
  if (
    state.manningSectionSummaryOpen ||
    state.manningSummarySaveCount > 0 ||
    state.changingPassword || els.changePasswordDialog.open ||
    els.rowDialog.open || els.mikaUploadDialog.open ||
    els.summaryReportDialog.open || els.leaveSummaryDialog.open ||
    els.idrSummaryDialog.open ||
    els.attendanceSummaryDialog.open ||
    els.tardinessSummaryDialog.open || els.tardinessEntryDialog.open ||
    els.noticeDialog.open || els.dropdownOptionsDialog.open ||
    els.confirmDialog.open ||
    state.isRefreshing || state.savingRow || state.savingMikaUpload ||
    state.deletingRow ||
    state.savingMomRows || state.savingMomCells > 0 ||
    state.savingTardinessEntry || state.savingDropdownOption ||
    state.isAttendanceSummaryLoading
  ) {
    state.appUpdatePending = true;
    toast("An update is ready and will apply after you finish this task.");
    return;
  }
  window.location.reload();
}

function applyPendingAppUpdate() {
  if (
    !state.appUpdatePending || state.isRefreshing || state.savingRow ||
    state.savingMikaUpload ||
    state.manningSummarySaveCount > 0 ||
    state.changingPassword ||
    state.deletingRow || state.savingMomRows || state.savingMomCells > 0
    || state.savingTardinessEntry || state.savingDropdownOption ||
    state.isAttendanceSummaryLoading
  ) return;
  if (
    state.manningSectionSummaryOpen ||
    els.changePasswordDialog.open ||
    els.rowDialog.open || els.mikaUploadDialog.open ||
    els.summaryReportDialog.open || els.leaveSummaryDialog.open ||
    els.idrSummaryDialog.open ||
    els.attendanceSummaryDialog.open ||
    els.tardinessSummaryDialog.open || els.tardinessEntryDialog.open ||
    els.noticeDialog.open || els.dropdownOptionsDialog.open ||
    els.confirmDialog.open
  ) return;
  state.appUpdatePending = false;
  window.location.reload();
}

function detectHeaderRow(values) {
  let bestRowNumber = 0;
  let bestScore = 1;
  const rowsToScan = Math.min(values.length, 50);

  for (let index = 0; index < rowsToScan; index++) {
    const labels = (values[index] || [])
      .map((cell) => String(cell ?? "").trim())
      .filter((cell) => cell && cell.length <= 80 && !/^(?:[-+]?\d[\d,]*(?:\.\d+)?|https?:\/\/|[^\s@]+@[^\s@]+\.[^\s@]+|\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4})$/i.test(cell));
    // The widest row of distinct short text is the best header candidate; ties keep the earliest row.
    const score = new Set(labels.map((label) => label.toLowerCase())).size;
    if (score > bestScore) {
      bestScore = score;
      bestRowNumber = index + 1;
    }
  }

  return bestRowNumber;
}

function updateDashboardStats(visibleRows = filteredRows()) {
  const isSilReport = isSilMasterlistSheet();
  const isReportsSil = isReportsSilSheet();
  const isAttendance = isAttendanceDashboard();
  const hasAttendanceSources = state.sources.some((source) =>
    dashboardKey(source.category) === "attendance"
  );
  const isReportsDashboard = state.activeDashboard === "others" ||
    dashboardKey(state.activeDashboard) === "reports";
  const isMomDashboard = dashboardKey(state.activeDashboard) === "dashboard 1";
  const isTardinessDashboard = isTardinessSummaryDashboard();
  els.tableToolbar.classList.toggle(
    "tardiness-table-toolbar",
    isTardinessDashboard,
  );
  els.tableSearchWrap.classList.toggle(
    "hidden",
    isReportsMainFileReportSheet() || isMomDashboard,
  );
  els.attendanceSummaryButton.classList.toggle(
    "hidden",
    !isAttendance || !hasAttendanceSources,
  );
  els.attendanceSummaryButton.disabled = state.isAttendanceSummaryLoading;
  els.momSummaryStats.classList.toggle("hidden", !isMomDashboard);
  els.tardinessSummaryAction.classList.toggle("hidden", !isTardinessDashboard);
  if (isMomDashboard) updateMomSummary(visibleRows);
  els.statsGrid.classList.toggle(
    "hidden",
    isSilReport || isReportsDashboard || isAttendance || isMomDashboard ||
      isTardinessDashboard,
  );
  els.tableCard.classList.toggle("attendance-table", isAttendance);
  els.tableCard.classList.toggle("mom-table", isMomDashboard);
  els.silReportPanel.classList.toggle("hidden", !isSilReport);
  els.reportsSilChartPanel.classList.toggle("hidden", !isReportsSil);
  if (isSilReport) updateSilReportTotal(visibleRows);
  if (isReportsSil) renderReportsSilChart(visibleRows);

  if (isMasterlistDashboard()) {
    els.totalCountLabel.textContent = "TOTAL ACTIVE";
    els.visibleCountLabel.textContent = "TOTAL INACTIVE";
    const counts = state.masterlistStatusCounts;
    els.totalCount.textContent = counts ? String(counts.active) : state.headers.length ? "—" : "0";
    els.visibleCount.textContent = counts ? String(counts.inactive) : state.headers.length ? "—" : "0";
    return;
  }

  if (isLeaveMonitoringSheet()) {
    els.totalCountLabel.textContent = "TOTAL LEAVE REQUESTS";
    els.visibleCountLabel.textContent = "TOTAL LEAVE DAYS";
    const leaveDaysIndex = state.headers.findIndex((header) =>
      normalizeHeader(header) === "noofdays"
    );
    const totalLeaveDays = leaveDaysIndex < 0
      ? 0
      : state.rows.reduce((total, row) => {
        const value = Number(row[leaveDaysIndex]);
        return total + (Number.isFinite(value) && value > 0 ? value : 0);
      }, 0);
    els.totalCount.textContent = String(state.rows.length);
    els.visibleCount.textContent = String(totalLeaveDays);
    return;
  }

  els.totalCountLabel.textContent = "Total apps";
  els.visibleCountLabel.textContent = "Visible rows";
  els.totalCount.textContent = String(state.rows.length);
  els.visibleCount.textContent = String(visibleRows.length);
}

function renderLeaveMonitoringSummary() {
  els.leaveSummaryNotice.textContent = "";
  els.leaveSummaryNotice.classList.add("hidden");
  els.leaveTypeSummaryHead.replaceChildren();
  els.leaveTypeSummaryBody.replaceChildren();
  els.leaveStatusSummaryHead.replaceChildren();
  els.leaveStatusSummaryBody.replaceChildren();

  const getIndex = (aliases) => state.headers.findIndex((header) =>
    aliases.includes(normalizeHeader(header))
  );
  const areaIndex = getIndex([
    "sectionbldg",
    "sectionbuilding",
    "section",
    "area",
    "areaassignmentsection",
  ]);
  const leaveTypeIndex = getIndex(["leavetype", "typeofleave"]);
  const statusIndex = getIndex(["status"]);
  const approverIndex = getIndex([
    "approvebyint",
    "approvedbyint",
    "approveby",
    "approvedby",
  ]);
  const missingColumns = [
    areaIndex < 0 ? "AREA/SECTION BLDG" : "",
    leaveTypeIndex < 0 ? "LEAVE TYPE" : "",
    statusIndex < 0 ? "STATUS" : "",
  ].filter(Boolean);
  if (missingColumns.length) {
    els.leaveSummaryNotice.textContent =
      `The summary could not find these required columns: ${missingColumns.join(", ")}.`;
    els.leaveSummaryNotice.classList.remove("hidden");
    return;
  }

  const leaveTypes = new Map();
  [...LEAVE_TYPE_OPTIONS, ...getDashboardDropdownOptionValues(
    "leavetype",
    LEAVE_TYPE_OPTIONS,
  )].forEach((value) => {
    const label = String(value).trim();
    const key = normalizeHeader(label);
    if (key && !leaveTypes.has(key)) leaveTypes.set(key, label);
  });
  const statuses = ["APPROVED", "PENDING", "CANCELLED", "DISAPPROVED"];
  const groups = new Map();
  const normalizeStatus = (value) => {
    const status = normalizeHeader(value);
    return status === "dissapproved" ? "disapproved" : status;
  };
  const addApprover = (map, value) => {
    const name = String(value ?? "").trim();
    const key = normalizeHeader(name);
    if (name && key && !map.has(key)) map.set(key, name);
  };

  state.rows.forEach((row) => {
    const area = String(row[areaIndex] ?? "").trim() || "(NO AREA)";
    const areaKey = normalizeHeader(area);
    if (!groups.has(areaKey)) {
      groups.set(areaKey, {
        area,
        recordCount: 0,
        leaveTypeCounts: new Map(),
        statusCounts: new Map(statuses.map((status) => [
          normalizeHeader(status),
          0,
        ])),
        approvedNames: new Map(),
      });
    }

    const group = groups.get(areaKey);
    group.recordCount += 1;
    const leaveType = String(row[leaveTypeIndex] ?? "").trim();
    const leaveTypeKey = normalizeHeader(leaveType);
    if (leaveTypeKey) {
      if (!leaveTypes.has(leaveTypeKey)) leaveTypes.set(leaveTypeKey, leaveType);
      group.leaveTypeCounts.set(
        leaveTypeKey,
        (group.leaveTypeCounts.get(leaveTypeKey) || 0) + 1,
      );
    }

    const statusKey = normalizeStatus(row[statusIndex]);
    if (group.statusCounts.has(statusKey)) {
      group.statusCounts.set(statusKey, group.statusCounts.get(statusKey) + 1);
    }
    if (approverIndex >= 0 && statusKey === "approved") {
      addApprover(group.approvedNames, row[approverIndex]);
    }
  });

  const orderedTypes = [...leaveTypes.entries()];
  const typeTotals = new Map(orderedTypes.map(([key]) => [key, 0]));
  const statusTotals = new Map(statuses.map((status) => [
    normalizeHeader(status),
    0,
  ]));
  const appendCell = (row, value, isHeader = false) => {
    const cell = document.createElement(isHeader ? "th" : "td");
    if (isHeader) cell.scope = "col";
    cell.textContent = String(value);
    row.appendChild(cell);
  };
  const appendNames = (names) => [...names.values()]
    .sort((first, second) => first.localeCompare(second, undefined, {
      sensitivity: "base",
    }))
    .join(", ") || "—";
  const appendHeader = (head, labels) => {
    const row = document.createElement("tr");
    labels.forEach((label) => appendCell(row, label, true));
    head.appendChild(row);
  };
  const appendTotalsRow = (body, values) => {
    const row = document.createElement("tr");
    row.className = "leave-summary-total-row";
    values.forEach((value) => appendCell(row, value));
    body.appendChild(row);
  };

  appendHeader(els.leaveTypeSummaryHead, [
    "AREA",
    ...orderedTypes.map(([, label]) => label),
    "TOTAL",
  ]);
  appendHeader(els.leaveStatusSummaryHead, [
    "AREA",
    ...statuses,
    "TOTAL",
    "APPROVED BY",
  ]);

  const totalLeaveRequests = state.rows.length;
  [...groups.values()]
    .sort((first, second) => first.area.localeCompare(second.area, undefined, {
      sensitivity: "base",
    }))
    .forEach((group) => {
      const typeRow = document.createElement("tr");
      appendCell(typeRow, group.area);
      orderedTypes.forEach(([key]) => {
        const count = group.leaveTypeCounts.get(key) || 0;
        typeTotals.set(key, typeTotals.get(key) + count);
        appendCell(typeRow, count);
      });
      appendCell(typeRow, group.recordCount);
      els.leaveTypeSummaryBody.appendChild(typeRow);

      const statusRow = document.createElement("tr");
      appendCell(statusRow, group.area);
      statuses.forEach((status) => {
        const key = normalizeHeader(status);
        const count = group.statusCounts.get(key) || 0;
        statusTotals.set(key, statusTotals.get(key) + count);
        appendCell(statusRow, count);
      });
      appendCell(statusRow, group.recordCount);
      appendCell(statusRow, appendNames(group.approvedNames));
      els.leaveStatusSummaryBody.appendChild(statusRow);
    });

  appendTotalsRow(els.leaveTypeSummaryBody, [
    "TOTAL",
    ...orderedTypes.map(([key]) => typeTotals.get(key)),
    totalLeaveRequests,
  ]);
  appendTotalsRow(els.leaveStatusSummaryBody, [
    "TOTAL",
    ...statuses.map((status) => statusTotals.get(normalizeHeader(status))),
    totalLeaveRequests,
    "",
  ]);
}

function renderManningSectionSummary() {
  els.manningSectionSummaryNotice.textContent = "";
  els.manningSectionSummaryNotice.classList.add("hidden");
  els.manningSectionSummaryHead.replaceChildren();
  els.manningSectionSummaryBody.replaceChildren();
  els.manningSectionSummaryTableView.classList.add("hidden");
  els.manningSectionSummaryChartView.classList.remove("hidden");
  els.manningSectionSummaryChartButton.textContent = "SHOW TABLE";
  els.manningSectionSummaryChartButton.setAttribute("aria-pressed", "true");

  const sectionIndex = state.headers.findIndex((header) =>
    ["section", "sectionbldg", "areaassignmentsection", "areaassignment"]
      .includes(normalizeHeader(header))
  );
  if (sectionIndex < 0) {
    els.manningSectionSummaryNotice.textContent =
      state.headers.length
        ? "This sheet has no section column; the saved section roster is shown."
        : "No spreadsheet is selected; the saved section roster is shown.";
    els.manningSectionSummaryNotice.classList.remove("hidden");
  }
  const activeBySection = new Map();
  if (sectionIndex >= 0) {
    state.rows.forEach((sourceRow) => {
      const section = String(sourceRow[sectionIndex] ?? "").trim();
      if (!section) return;
      const key = normalizeHeader(section);
      const existing = activeBySection.get(key);
      activeBySection.set(key, {
        section: existing?.section || section,
        active: (existing?.active || 0) + 1,
      });
    });
  }
  const baselineSections = [
    ["COMPLIANCE", 2],
    ["COMPLIANCE - RELIEVER", 1],
    ["COORDINATOR", 4],
    ["CROSS TRAINEE - PM", 2],
    ["FG", 30],
    ["FG-SANDOVAL", 16],
    ["FLO", 24],
    ["FLO - BUFFER", 5],
    ["PM", 19],
    ["PRE-WEIGHING", 2],
    ["RAW MAT", 13],
    ["RELIEVER - GEN WORKER", 7],
    ["SALES", 3],
    ["Transport", 19],
    ["WASHING AREA", 8],
    ["WIP", 37],
    ["WIP - SEASONAL", 5],
  ];
  // Keep the requested section roster visible; live counts override the reference values.
  const baselineKeys = new Set(baselineSections.map(([section]) => normalizeHeader(section)));
  const rows = baselineSections.map(([section, fallbackActive]) => [
    section,
    "",
    "",
    "",
    "",
    activeBySection.get(normalizeHeader(section))?.active ?? fallbackActive,
    "",
  ]);
  [...activeBySection.values()]
    .filter(({ section }) => !baselineKeys.has(normalizeHeader(section)))
    .sort((first, second) => first.section.localeCompare(second.section))
    .forEach(({ section, active }) => rows.push([section, "", "", "", "", active, ""]));
  const savedEdits = state.manningSummaryEdits;
  rows.forEach((row) => {
    const saved = savedEdits[normalizeHeader(row[0])];
    if (!saved || typeof saved !== "object") return;
    [1, 2, 3, 4, 6].forEach((fieldIndex) => {
      if (typeof saved[fieldIndex] === "string") row[fieldIndex] = saved[fieldIndex];
    });
  });

  const appendCell = (row, value, isHeader = false) => {
    const cell = document.createElement(isHeader ? "th" : "td");
    if (isHeader) cell.scope = "col";
    cell.textContent = String(value);
    row.appendChild(cell);
    return cell;
  };
  const getRequirementStatus = (item) => {
    const hasRequiredCount = [3, 4].some((index) =>
      String(item[index] ?? "").trim() !== ""
    );
    const lacking = Math.max(
      0,
      Number(item[3] || 0) + Number(item[4] || 0) - Number(item[5] || 0),
    );
    return {
      lacking,
      status: !hasRequiredCount
        ? "PENDING"
        : lacking === 0
        ? "COMPLETE"
        : "LACKING / PENDING",
    };
  };
  const header = document.createElement("tr");
  [
    "SECTION",
    "ASSIGNED COORDINATOR",
    "TRAINING COOR",
    "SEASONAL FROM CLIENT REQ",
    "CLIENT REQ",
    "ACTIVE",
    "LACKING",
    "STATUS",
    "NAME OF RELIEVER",
  ].forEach((label) => appendCell(header, label, true));
  els.manningSectionSummaryHead.appendChild(header);

  const totalRow = document.createElement("tr");
  totalRow.className = "manning-section-summary-total-row";
  appendCell(totalRow, "TOTAL");
  [1, 2, 3].forEach(() => appendCell(totalRow, ""));
  const totalClientReqCell = appendCell(totalRow, "0");
  const totalActiveCell = appendCell(totalRow, "0");
  const totalLackingCell = appendCell(totalRow, "0");
  [7, 8].forEach(() => appendCell(totalRow, ""));
  const totalForField = (fieldIndex) =>
    rows.reduce((total, item) => {
      const value = Number(String(item[fieldIndex] ?? "").replace(/,/g, ""));
      return total + (Number.isFinite(value) ? value : 0);
    }, 0);
  const updateTotals = () => {
    const formatTotal = (value) => new Intl.NumberFormat("en-US", {
      maximumFractionDigits: 2,
    }).format(value);
    totalClientReqCell.textContent = formatTotal(totalForField(4));
    totalActiveCell.textContent = formatTotal(totalForField(5));
    totalLackingCell.textContent = formatTotal(
      rows.reduce((total, item) => total + getRequirementStatus(item).lacking, 0),
    );
  };
  const collectEdits = () => {
    const edits = {};
    rows.forEach((item) => {
      edits[normalizeHeader(item[0])] = {
        1: item[1],
        2: item[2],
        3: item[3],
        4: item[4],
        6: item[6],
      };
    });
    return edits;
  };
  const saveDraft = () => {
    const edits = collectEdits();
    state.manningSummaryEdits = edits;
    state.manningSummarySaveVersion += 1;
    const error = saveLocalManningSummaryEdits(edits, true);
    if (error) {
      els.manningSectionSummaryNotice.textContent =
        "Could not save this edit on the device.";
      els.manningSectionSummaryNotice.classList.remove("hidden");
    }
  };
  const save = () => {
    try {
      const edits = collectEdits();
      state.manningSummaryEdits = edits;
      saveManningSummaryEdits(edits);
    } catch (error) {
      console.error("Could not prepare shared Manning summary edits:", error);
      els.manningSectionSummaryNotice.textContent =
        "Could not prepare the shared summary edits.";
      els.manningSectionSummaryNotice.classList.remove("hidden");
    }
  };
  rows.forEach((item) => {
    const row = document.createElement("tr");
    appendCell(row, item[0]);
    [1, 2, 3, 4].forEach((fieldIndex) => {
      const cell = document.createElement("td");
      const input = document.createElement("input");
      input.type = fieldIndex >= 3 ? "number" : "text";
      input.min = "0";
      input.step = "any";
      input.value = String(item[fieldIndex] ?? "");
      if (input.type === "text") input.value = input.value.toUpperCase();
      input.addEventListener("input", () => {
        if (input.type === "text") input.value = input.value.toUpperCase();
        item[fieldIndex] = input.value;
        const { lacking, status } = getRequirementStatus(item);
        row.children[6].textContent = String(lacking);
        row.children[7].textContent = status;
        row.children[7].className = status === "COMPLETE"
          ? "manning-section-summary-completed"
          : "manning-section-summary-pending";
        updateTotals();
        renderManningSectionSummaryChart(rows);
        saveDraft();
      });
      input.addEventListener("change", save);
      cell.appendChild(input);
      row.appendChild(cell);
    });
    appendCell(row, item[5]);
    const { lacking, status } = getRequirementStatus(item);
    appendCell(row, lacking);
    const statusCell = appendCell(row, status);
    statusCell.className = status === "COMPLETE"
      ? "manning-section-summary-completed"
      : "manning-section-summary-pending";
    const relieverCell = document.createElement("td");
    const reliever = document.createElement("input");
    reliever.type = "text";
    reliever.value = String(item[6] ?? "").toUpperCase();
    reliever.addEventListener("input", () => {
      reliever.value = reliever.value.toUpperCase();
      item[6] = reliever.value;
      saveDraft();
    });
    reliever.addEventListener("change", save);
    relieverCell.appendChild(reliever);
    row.appendChild(relieverCell);
    els.manningSectionSummaryBody.appendChild(row);
  });
  updateTotals();
  els.manningSectionSummaryBody.appendChild(totalRow);
  renderManningSectionSummaryChart(rows);
}

function renderManningSectionSummaryChart(rows) {
  const svgNamespace = "http://www.w3.org/2000/svg";
  const getNumber = (value) => {
    const number = Number(String(value ?? "").replace(/,/g, ""));
    return Number.isFinite(number) ? number : 0;
  };
  const metrics = rows.map((item) => ({
    section: String(item[0]),
    seasonal: getNumber(item[3]),
    client: getNumber(item[4]),
    required: getNumber(item[3]) + getNumber(item[4]),
    active: getNumber(item[5]),
    lacking: Math.max(
      0,
      getNumber(item[3]) + getNumber(item[4]) - getNumber(item[5]),
    ),
    status: !String(item[3] ?? "").trim() && !String(item[4] ?? "").trim()
      ? "PENDING"
      : getNumber(item[3]) + getNumber(item[4]) <= getNumber(item[5])
      ? "COMPLETE"
      : "LACKING / PENDING",
  }));
  const format = (value) => new Intl.NumberFormat("en-US", {
    maximumFractionDigits: 2,
  }).format(value);
  els.manningSummaryTotalRequired.textContent = format(
    metrics.reduce((total, item) => total + item.required, 0),
  );
  els.manningSummaryTotalActive.textContent = format(
    metrics.reduce((total, item) => total + item.active, 0),
  );

  const largestValue = Math.max(
    1,
    ...metrics.flatMap(({ required, active }) => [required, active]),
  );
  const maxValue = Math.max(10, Math.ceil(largestValue / 10) * 10);
  const chartWidth = Math.max(900, metrics.length * 62 + 80);
  const left = 48;
  const right = 28;
  const top = 42;
  const plotHeight = 235;
  const bottom = 128;
  const chartHeight = top + plotHeight + bottom;
  const plotWidth = chartWidth - left - right;
  const groupWidth = plotWidth / Math.max(metrics.length, 1);
  const barWidth = Math.min(18, groupWidth * 0.3);
  const barDepth = 6;
  const pairGap = 5;
  const barSvg = document.createElementNS(svgNamespace, "svg");
  barSvg.classList.add("manning-summary-bar-svg");
  barSvg.setAttribute("viewBox", `0 0 ${chartWidth} ${chartHeight}`);
  barSvg.setAttribute("role", "img");
  barSvg.setAttribute("aria-label", "Required and active staffing by section");
  const addBarElement = (tagName, attributes, text = "") => {
    const element = document.createElementNS(svgNamespace, tagName);
    Object.entries(attributes).forEach(([name, value]) =>
      element.setAttribute(name, String(value))
    );
    if (text) element.textContent = text;
    barSvg.appendChild(element);
    return element;
  };
  addBarElement("text", {
    x: left,
    y: 16,
    class: "bar-heading",
  }, "EMPLOYEE COUNT");
  for (let tick = 0; tick <= 4; tick += 1) {
    const value = (maxValue / 4) * tick;
    const y = top + plotHeight - (plotHeight / 4) * tick;
    addBarElement("line", {
      x1: left,
      y1: y,
      x2: chartWidth - right,
      y2: y,
      class: "bar-grid-line",
    });
    addBarElement("text", {
      x: left - 8,
      y: y + 3,
      "text-anchor": "end",
      class: "bar-axis-label",
    }, format(value));
  }
  metrics.forEach(({ section, required, active }, index) => {
    const centerX = left + groupWidth * (index + 0.5);
    const pairWidth = barWidth * 2 + pairGap;
    const baseY = top + plotHeight;
    [
      { label: "Required", value: required, className: "required" },
      { label: "Active", value: active, className: "active" },
    ].forEach((bar, seriesIndex) => {
      const x = centerX - pairWidth / 2 +
        seriesIndex * (barWidth + pairGap);
      const barHeight = (bar.value / maxValue) * plotHeight;
      const y = baseY - barHeight;
      if (barHeight > 0) {
        addBarElement("path", {
          d: `M ${x + barWidth} ${y} L ${x + barWidth + barDepth} ${y - barDepth} L ${x + barWidth + barDepth} ${baseY - barDepth} L ${x + barWidth} ${baseY} Z`,
          class: `bar-side ${bar.className}`,
        });
        addBarElement("path", {
          d: `M ${x} ${y} L ${x + barDepth} ${y - barDepth} L ${x + barWidth + barDepth} ${y - barDepth} L ${x + barWidth} ${y} Z`,
          class: `bar-top ${bar.className}`,
        });
        const rect = addBarElement("rect", {
          x,
          y,
          width: barWidth,
          height: barHeight,
          class: `bar-fill ${bar.className}`,
        });
        const title = document.createElementNS(svgNamespace, "title");
        title.textContent = `${section} - ${bar.label}: ${format(bar.value)}`;
        rect.appendChild(title);
      }
      addBarElement("text", {
        x: x + (barWidth + barDepth) / 2,
        y: Math.max(barHeight ? y - 5 : baseY - 5, top - 4),
        "text-anchor": "middle",
        class: "bar-value",
      }, format(bar.value));
    });
    const labelX = centerX + groupWidth * 0.36;
    const labelY = baseY + 18;
    addBarElement("text", {
      x: labelX,
      y: labelY,
      transform: `rotate(-52 ${labelX} ${labelY})`,
      "text-anchor": "end",
      class: "bar-section-label",
    }, section);
  });
  els.manningSummaryBarChart.replaceChildren(barSvg);

  const completeCount = metrics.filter(({ status }) => status === "COMPLETE").length;
  const pendingCount = metrics.length - completeCount;
  const totalSections = Math.max(metrics.length, 1);
  const pieSize = 220;
  const center = pieSize / 2;
  const radius = 82;
  const pieSvg = document.createElementNS(svgNamespace, "svg");
  pieSvg.setAttribute("viewBox", `0 0 ${pieSize} ${pieSize}`);
  pieSvg.setAttribute("role", "img");
  pieSvg.setAttribute(
    "aria-label",
    `${completeCount} complete sections, ${pendingCount} lacking or pending sections`,
  );
  const slices = [
    { label: "COMPLETE", count: completeCount, color: "#1d9a72" },
    { label: "LACKING / PENDING", count: pendingCount, color: "#f07836" },
  ];
  let angle = -Math.PI / 2;
  slices.forEach(({ label, count, color }) => {
    if (!count) return;
    const nextAngle = angle + (count / totalSections) * Math.PI * 2;
    const startX = center + radius * Math.cos(angle);
    const startY = center + radius * Math.sin(angle);
    const endX = center + radius * Math.cos(nextAngle);
    const endY = center + radius * Math.sin(nextAngle);
    const largeArc = nextAngle - angle > Math.PI ? 1 : 0;
    const slice = document.createElementNS(
      svgNamespace,
      count === totalSections ? "circle" : "path",
    );
    if (count === totalSections) {
      slice.setAttribute("cx", String(center));
      slice.setAttribute("cy", String(center));
      slice.setAttribute("r", String(radius));
    } else {
      slice.setAttribute(
        "d",
        `M ${center} ${center} L ${startX} ${startY} A ${radius} ${radius} 0 ${largeArc} 1 ${endX} ${endY} Z`,
      );
    }
    slice.setAttribute("fill", color);
    slice.setAttribute("stroke", "#fff");
    slice.setAttribute("stroke-width", "2");
    const title = document.createElementNS(svgNamespace, "title");
    title.textContent = `${label}: ${count}`;
    slice.appendChild(title);
    pieSvg.appendChild(slice);
    angle = nextAngle;
  });
  els.manningSummaryPieChart.replaceChildren(pieSvg);
  els.manningSummaryPieLegend.replaceChildren();
  slices.forEach(({ label, count, color }) => {
    const item = document.createElement("div");
    item.className = "manning-summary-pie-legend-item";
    const swatch = document.createElement("i");
    swatch.style.backgroundColor = color;
    const labelElement = document.createElement("span");
    labelElement.textContent = label;
    const countElement = document.createElement("strong");
    countElement.textContent =
      `${count} (${Math.round((count / totalSections) * 100)}%)`;
    item.append(swatch, labelElement, countElement);
    els.manningSummaryPieLegend.appendChild(item);
  });

  const heatmap = document.createElement("table");
  heatmap.className = "manning-summary-heatmap-table";
  const heatmapHead = document.createElement("thead");
  const headingRow = document.createElement("tr");
  ["SECTION", "SEASONAL", "CLIENT REQ", "ACTIVE", "LACKING"].forEach((label) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headingRow.appendChild(cell);
  });
  heatmapHead.appendChild(headingRow);
  heatmap.appendChild(heatmapHead);
  const heatmapBody = document.createElement("tbody");
  const columns = ["seasonal", "client", "active", "lacking"];
  const columnMaxima = columns.map((key) =>
    Math.max(1, ...metrics.map((item) => Math.abs(item[key])))
  );
  metrics.forEach((item) => {
    const row = document.createElement("tr");
    const sectionCell = document.createElement("th");
    sectionCell.scope = "row";
    sectionCell.textContent = item.section;
    row.appendChild(sectionCell);
    columns.forEach((key, index) => {
      const value = item[key];
      const intensity = Math.abs(value) / columnMaxima[index];
      const cell = document.createElement("td");
      cell.textContent = format(value);
      if (key === "lacking") {
        const color = value > 0
          ? [240, 120, 54]
          : value < 0
          ? [59, 111, 196]
          : [29, 154, 114];
        cell.style.backgroundColor =
          `rgba(${color.join(",")},${0.1 + intensity * 0.48})`;
      } else {
        cell.style.backgroundColor =
          `rgba(59,111,196,${0.08 + intensity * 0.42})`;
      }
      row.appendChild(cell);
    });
    heatmapBody.appendChild(row);
  });
  heatmap.appendChild(heatmapBody);
  els.manningSummaryHeatmap.replaceChildren(heatmap);
}

function getManningSummaryLocalStorageKey() {
  return `manning-summary-shared:${state.profile?.username || "user"}`;
}

function readLocalManningSummaryEdits() {
  const edits = {};
  let unsynced = false;
  const merge = (value) => {
    let parsed = value;
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return;
    if (
      parsed.summary && typeof parsed.summary === "object" &&
      !Array.isArray(parsed.summary)
    ) {
      unsynced = parsed.unsynced === true;
      parsed = parsed.summary;
    }
    Object.entries(parsed).forEach(([section, rawFields]) => {
      if (
        normalizeHeader(section) !== section || !rawFields ||
        typeof rawFields !== "object" || Array.isArray(rawFields)
      ) {
        return;
      }
      const fields = {};
      Object.entries(rawFields).forEach(([field, value]) => {
        if (["1", "2", "3", "4", "6"].includes(field) && typeof value === "string") {
          fields[field] = value;
        }
      });
      edits[section] = { ...edits[section], ...fields };
    });
  };
  let localError = null;
  try {
    const username = state.profile?.username || "user";
    const legacyPrefix = `manning-summary:${username}:`;
    const legacyKeys = [];
    for (let index = 0; index < localStorage.length; index += 1) {
      const key = localStorage.key(index);
      if (key?.startsWith(legacyPrefix)) legacyKeys.push(key);
    }
    const currentKey =
      `${legacyPrefix}${state.spreadsheetId || "sheet"}:${state.sheetName || ""}`;
    legacyKeys.sort((first, second) =>
      first === currentKey ? 1 : second === currentKey ? -1 : 0
    );
    legacyKeys.forEach((key) => {
      const saved = localStorage.getItem(key);
      if (!saved) return;
      try {
        merge(JSON.parse(saved));
      } catch (error) {
        console.warn("Could not read a previous Manning summary cache:", error);
      }
    });
    const shared = localStorage.getItem(getManningSummaryLocalStorageKey());
    if (shared) {
      try {
        merge(JSON.parse(shared));
      } catch (error) {
        console.warn("Could not read the shared Manning summary cache:", error);
      }
    }
  } catch (error) {
    console.error("Could not read Manning summary data from this device:", error);
    localError = error;
  }
  return {
    edits: Object.keys(edits).length ? edits : null,
    unsynced,
    localError,
  };
}

function saveLocalManningSummaryEdits(edits, unsynced) {
  try {
    localStorage.setItem(
      getManningSummaryLocalStorageKey(),
      JSON.stringify({
        summary: edits,
        updatedAt: new Date().toISOString(),
        unsynced,
      }),
    );
    return null;
  } catch (error) {
    console.error("Could not save Manning summary data on this device:", error);
    return error;
  }
}

function saveManningSummaryEdits(edits) {
  const version = ++state.manningSummarySaveVersion;
  const localError = saveLocalManningSummaryEdits(edits, true);
  state.manningSummarySaveCount += 1;
  state.manningSummarySaveQueue = state.manningSummarySaveQueue
    .catch(() => {})
    .then(async () => {
      try {
        await api("manningSummarySave", { summary: edits });
        if (version === state.manningSummarySaveVersion) {
          const cacheError = saveLocalManningSummaryEdits(edits, false);
          els.manningSectionSummaryNotice.textContent = cacheError
            ? "Shared summary saved, but this device could not cache it."
            : "Shared summary saved.";
          els.manningSectionSummaryNotice.classList.remove("hidden");
        }
      } catch (error) {
        console.error("Could not save shared Manning summary:", error);
        if (version === state.manningSummarySaveVersion) {
          els.manningSectionSummaryNotice.textContent = localError
            ? `Could not save on this device or sync to the cloud. ${error.message || ""}`.trim()
            : `Saved on this device only; cloud sync failed. ${error.message || ""}`.trim();
          els.manningSectionSummaryNotice.classList.remove("hidden");
        }
      } finally {
        state.manningSummarySaveCount -= 1;
        applyPendingAppUpdate();
      }
    });
}

async function openManningSectionSummaryPage() {
  const loadToken = ++state.manningSummaryLoadToken;
  state.manningSectionSummaryOpen = true;
  document.body.classList.add("manning-summary-open");
  els.manningDashboardView.classList.add("hidden");
  els.comingSoonView.classList.add("hidden");
  els.manningSectionSummaryPage.classList.remove("hidden");
  els.manningSectionSummaryNotice.textContent = "Loading shared summary...";
  els.manningSectionSummaryNotice.classList.remove("hidden");
  els.manningSectionSummaryTableView.classList.add("hidden");
  els.manningSectionSummaryChartView.classList.add("hidden");
  els.manningSectionSummaryChartButton.disabled = true;
  const localSummary = readLocalManningSummaryEdits();
  try {
    const result = await api("manningSummaryLoad");
    if (loadToken !== state.manningSummaryLoadToken) return;
    const saved = result?.summary;
    const serverEdits = saved && typeof saved === "object" &&
        !Array.isArray(saved)
      ? saved
      : {};
    if (localSummary.unsynced && localSummary.edits) {
      state.manningSummaryEdits = localSummary.edits;
      await api("manningSummarySave", {
        summary: state.manningSummaryEdits,
      });
    } else if (Object.keys(serverEdits).length) {
      state.manningSummaryEdits = serverEdits;
    } else if (localSummary.edits) {
      state.manningSummaryEdits = localSummary.edits;
      await api("manningSummarySave", {
        summary: state.manningSummaryEdits,
      });
    } else {
      state.manningSummaryEdits = {};
    }
    if (loadToken !== state.manningSummaryLoadToken) return;
    const cacheError = saveLocalManningSummaryEdits(
      state.manningSummaryEdits,
      false,
    );
    renderManningSectionSummary();
    if (cacheError) {
      els.manningSectionSummaryNotice.textContent =
        "Shared data loaded, but this device could not cache it.";
      els.manningSectionSummaryNotice.classList.remove("hidden");
    }
  } catch (error) {
    console.error("Could not load shared Manning summary:", error);
    if (loadToken !== state.manningSummaryLoadToken) return;
    state.manningSummaryEdits = localSummary.edits || {};
    renderManningSectionSummary();
    const localStatus = localSummary.edits
      ? "Showing this device's saved data."
      : localSummary.localError
      ? "This device's storage is unavailable."
      : "You can edit; changes will be saved on this device.";
    els.manningSectionSummaryNotice.textContent =
      `${localStatus} Cloud sync unavailable. ${error.message || ""}`.trim();
    if (localSummary.localError) {
      els.manningSectionSummaryNotice.textContent +=
        " Local storage could not be read.";
    }
    els.manningSectionSummaryNotice.classList.remove("hidden");
  } finally {
    if (loadToken === state.manningSummaryLoadToken) {
      els.manningSectionSummaryChartButton.disabled = false;
    }
  }
}

function closeManningSectionSummaryPage() {
  state.manningSectionSummaryOpen = false;
  state.manningSummaryLoadToken += 1;
  document.body.classList.remove("manning-summary-open");
  els.manningSectionSummaryPage.classList.add("hidden");
  if (isDataDashboard(state.activeDashboard)) {
    els.manningDashboardView.classList.remove("hidden");
  } else {
    els.comingSoonView.classList.remove("hidden");
  }
  applyPendingAppUpdate();
}

function renderTardinessSummary(rows) {
  state.tardinessSummaryRows = rows;
  if (isAbsentMonitoringDashboard()) {
    renderAbsentMonitoringSummary(rows);
    return;
  }
  els.tardinessAreaDetailSection.classList.remove("hidden");
  els.tardinessAreaDetailTitle.textContent = "DETAILS BY AREA";
  els.tardinessAreaFilterControl.classList.remove("hidden");
  els.absentEntryFilterByControl.classList.add("hidden");
  els.absentEntryFilterValueControl.classList.add("hidden");
  const monitoringLabel = getMonitoringLabel();
  els.tardinessSummaryDialogTitle.textContent =
    `${monitoringLabel.toUpperCase()} MONITORING SUMMARY`;
  els.tardinessSummaryDialog.querySelector(".summary-report-panel")
    .setAttribute(
      "aria-label",
      `${monitoringLabel} summary by area and late range`,
    );
  els.tardinessSummaryHead.replaceChildren();
  els.tardinessSummaryBody.replaceChildren();
  els.tardinessAreaDetailBody.replaceChildren();
  els.tardinessSummaryNotice.textContent = "";
  els.tardinessSummaryNotice.classList.add("hidden");

  const areaIndex = getTardinessColumnIndex([
    "SECTION BLDG",
    "SECTION/BLDG",
    "AREA ASSIGNMENT/SECTION",
    "AREA",
  ]);
  const lateRangeIndex = getTardinessColumnIndex(["LATE RANGE"]);
  if (areaIndex < 0 || lateRangeIndex < 0) {
    els.tardinessSummaryNotice.textContent =
      "The summary needs unique SECTION BLDG and LATE RANGE columns.";
    els.tardinessSummaryNotice.classList.remove("hidden");
    els.tardinessAreaFilter.replaceChildren(new Option("ALL AREAS", "__ALL__"));
    els.tardinessAreaDetailNotice.textContent =
      "Area details cannot load without a unique area column.";
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }

  const ranges = TARDINESS_SUMMARY_RANGES;
  const rangeIndexes = new Map(
    ranges.map((range, index) => [normalizeHeader(range), index]),
  );
  const groups = new Map();
  rows.forEach((row) => {
    const area = String(row[areaIndex] ?? "").trim().toUpperCase() || "(NO AREA)";
    if (!groups.has(area)) {
      groups.set(area, new Array(ranges.length).fill(0));
    }
    const rangeIndex = rangeIndexes.get(normalizeHeader(row[lateRangeIndex]));
    if (rangeIndex !== undefined) groups.get(area)[rangeIndex] += 1;
  });
  const areas = [...new Set(rows.map((row) =>
    String(row[areaIndex] ?? "").trim().toUpperCase() || "(NO AREA)"
  ))].sort((a, b) => a.localeCompare(b));
  els.tardinessAreaFilter.replaceChildren(new Option("ALL AREAS", "__ALL__"));
  areas.forEach((area) => els.tardinessAreaFilter.add(new Option(area, area)));
  els.tardinessAreaFilter.value = "__ALL__";
  renderTardinessAreaDetails(rows);

  const headerRow = document.createElement("tr");
  ["AREA", ...ranges, "TOTAL"].forEach((label) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headerRow.appendChild(cell);
  });
  els.tardinessSummaryHead.appendChild(headerRow);

  if (!groups.size) {
    els.tardinessSummaryNotice.textContent =
      `No ${monitoringLabel.toLowerCase()} records to summarize.`;
    els.tardinessSummaryNotice.classList.remove("hidden");
    return;
  }

  const totals = new Array(ranges.length).fill(0);
  groups.forEach((counts, area) => {
    const row = document.createElement("tr");
    const areaCell = document.createElement("td");
    areaCell.textContent = area;
    row.appendChild(areaCell);
    let areaTotal = 0;
    counts.forEach((count, index) => {
      totals[index] += count;
      areaTotal += count;
      const cell = document.createElement("td");
      cell.textContent = String(count);
      row.appendChild(cell);
    });
    const totalCell = document.createElement("td");
    totalCell.textContent = String(areaTotal);
    row.appendChild(totalCell);
    els.tardinessSummaryBody.appendChild(row);
  });

  const totalRow = document.createElement("tr");
  totalRow.className = "summary-report-grand-total tardiness-summary-grand-total";
  const totalLabel = document.createElement("td");
  totalLabel.textContent = "TOTAL";
  totalRow.appendChild(totalLabel);
  let grandTotal = 0;
  totals.forEach((count) => {
    grandTotal += count;
    const cell = document.createElement("td");
    cell.textContent = String(count);
    totalRow.appendChild(cell);
  });
  const grandTotalCell = document.createElement("td");
  grandTotalCell.textContent = String(grandTotal);
  totalRow.appendChild(grandTotalCell);
  els.tardinessSummaryBody.appendChild(totalRow);
}

function renderAbsentMonitoringSummary(rows) {
  els.tardinessSummaryDialogTitle.textContent = "ABSENT MONITORING SUMMARY";
  els.tardinessSummaryDialog.querySelector(".summary-report-panel")
    .setAttribute(
      "aria-label",
      "Absent summary by SECTION-BLDG and TYPE OF LEAVE",
    );
  els.tardinessAreaDetailSection.classList.remove("hidden");
  els.tardinessAreaDetailTitle.textContent = "ABSENT ENTRY LIST";
  els.tardinessAreaFilterControl.classList.add("hidden");
  els.absentEntryFilterByControl.classList.remove("hidden");
  els.absentEntryFilterValueControl.classList.remove("hidden");
  els.tardinessSummaryHead.replaceChildren();
  els.tardinessSummaryBody.replaceChildren();
  els.tardinessSummaryNotice.textContent = "";
  els.tardinessSummaryNotice.classList.add("hidden");

  const sectionIndex = getTardinessColumnIndex([
    "SECTION-BLDG",
    "SECTION BLDG",
    "SECTION/BLDG",
  ]);
  const typeIndex = getTardinessColumnIndex(["TYPE OF LEAVE"]);
  if (sectionIndex < 0 || typeIndex < 0) {
    els.tardinessSummaryNotice.textContent =
      "The summary needs unique SECTION-BLDG and TYPE OF LEAVE columns.";
    els.tardinessSummaryNotice.classList.remove("hidden");
    return;
  }
  renderAbsentEntryList(rows);

  const typeOfLeaveSelect = els.tardinessEntryFields.querySelector(
    '[data-monitoring-entry-group="absent"] [data-monitoring-entry-field="typeofleave"]',
  );
  const typeColumns = Array.from(typeOfLeaveSelect.options)
    .filter((option) => option.value)
    .map((option) => ({
      key: normalizeHeader(option.value),
      label: option.textContent.trim().toUpperCase(),
    }));
  const typeColumnKeys = new Set(typeColumns.map(({ key }) => key));
  rows.forEach((row) => {
    const type = String(row[typeIndex] ?? "").trim();
    const key = normalizeHeader(type);
    if (key && !typeColumnKeys.has(key)) {
      typeColumnKeys.add(key);
      typeColumns.push({ key, label: type.toUpperCase() });
    } else if (!key && !typeColumnKeys.has("__NO_TYPE__")) {
      typeColumnKeys.add("__NO_TYPE__");
      typeColumns.push({ key: "__NO_TYPE__", label: "(NO TYPE OF LEAVE)" });
    }
  });

  const typeColumnIndexes = new Map(
    typeColumns.map(({ key }, index) => [key, index]),
  );
  const groups = new Map();
  rows.forEach((row) => {
    const section = String(row[sectionIndex] ?? "").trim().toUpperCase() ||
      "(NO SECTION-BLDG)";
    const type = normalizeHeader(row[typeIndex]) || "__NO_TYPE__";
    const typeColumnIndex = typeColumnIndexes.get(type);
    if (typeColumnIndex === undefined) return;
    if (!groups.has(section)) {
      groups.set(section, new Array(typeColumns.length).fill(0));
    }
    groups.get(section)[typeColumnIndex] += 1;
  });

  const headerRow = document.createElement("tr");
  ["SECTION-BLDG", ...typeColumns.map(({ label }) => label), "TOTAL"]
    .forEach((label) => {
      const cell = document.createElement("th");
      cell.scope = "col";
      cell.textContent = label;
      headerRow.appendChild(cell);
    });
  els.tardinessSummaryHead.appendChild(headerRow);

  if (!groups.size) {
    els.tardinessSummaryNotice.textContent =
      "No absent records to summarize.";
    els.tardinessSummaryNotice.classList.remove("hidden");
    return;
  }

  const totals = new Array(typeColumns.length).fill(0);
  [...groups.entries()]
    .sort(([first], [second]) => first.localeCompare(second))
    .forEach(([section, counts]) => {
      const row = document.createElement("tr");
      const sectionCell = document.createElement("td");
      sectionCell.textContent = section;
      row.appendChild(sectionCell);
      let sectionTotal = 0;
      counts.forEach((count, index) => {
        totals[index] += count;
        sectionTotal += count;
        const cell = document.createElement("td");
        cell.textContent = String(count);
        row.appendChild(cell);
      });
      const totalCell = document.createElement("td");
      totalCell.textContent = String(sectionTotal);
      row.appendChild(totalCell);
      els.tardinessSummaryBody.appendChild(row);
    });

  const totalRow = document.createElement("tr");
  totalRow.className = "summary-report-grand-total tardiness-summary-grand-total";
  const totalLabel = document.createElement("td");
  totalLabel.textContent = "TOTAL";
  totalRow.appendChild(totalLabel);
  let grandTotal = 0;
  totals.forEach((count) => {
    grandTotal += count;
    const cell = document.createElement("td");
    cell.textContent = String(count);
    totalRow.appendChild(cell);
  });
  const grandTotalCell = document.createElement("td");
  grandTotalCell.textContent = String(grandTotal);
  totalRow.appendChild(grandTotalCell);
  els.tardinessSummaryBody.appendChild(totalRow);
}

function renderAbsentEntryList(rows) {
  const filterBy = els.absentEntryFilterBy.value === "typeofleave"
    ? "typeofleave"
    : "sectionbldg";
  const fields = [
    { label: "DATE", aliases: ["DATE"] },
    { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
    {
      label: "FULL NAME",
      aliases: ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
    },
    { label: "RELIEVERS", aliases: ["RELIEVERS"] },
    { label: "POSITION", aliases: ["POSITION"] },
    {
      label: "SECTION-BLDG",
      aliases: ["SECTION-BLDG", "SECTION BLDG", "SECTION/BLDG"],
    },
    {
      label: "SPECIFIC REASON OF ABSENT",
      aliases: ["SPECIFIC REASON OF ABSENT"],
    },
    { label: "TYPE OF LEAVE", aliases: ["TYPE OF LEAVE"] },
  ].map((field) => ({
    ...field,
    index: getTardinessColumnIndex(field.aliases),
  }));
  const missingFields = fields
    .filter((field) => field.index < 0)
    .map((field) => field.label);
  els.tardinessAreaDetailHead.replaceChildren();
  els.tardinessAreaDetailBody.replaceChildren();
  els.tardinessAreaDetailNotice.textContent = "";
  els.tardinessAreaDetailNotice.classList.add("hidden");
  if (missingFields.length) {
    els.tardinessAreaDetailNotice.textContent =
      `The absent entry list needs these columns: ${missingFields.join(", ")}.`;
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }

  const filterField = fields.find((field) => field.label ===
    (filterBy === "sectionbldg" ? "SECTION-BLDG" : "TYPE OF LEAVE"));
  const filterLabel = filterBy === "sectionbldg"
    ? "SECTION-BLDG"
    : "TYPE OF LEAVE";
  els.absentEntryFilterValueTitle.textContent = filterLabel;
  const filterValues = [...new Set(rows.map((row) =>
    String(row[filterField.index] ?? "").trim().toUpperCase() ||
      `(NO ${filterLabel})`
  ))].sort((first, second) => first.localeCompare(second));
  const previousValue = els.absentEntryFilterValue.value;
  els.absentEntryFilterValue.replaceChildren(
    new Option(`ALL ${filterLabel}`, "__ALL__"),
    ...filterValues.map((value) => new Option(value, value)),
  );
  els.absentEntryFilterValue.value = filterValues.includes(previousValue)
    ? previousValue
    : "__ALL__";

  const headerRow = document.createElement("tr");
  fields.forEach(({ label }) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headerRow.appendChild(cell);
  });
  els.tardinessAreaDetailHead.appendChild(headerRow);

  const selectedValue = els.absentEntryFilterValue.value;
  const visibleRows = rows.filter((row) => {
    if (selectedValue === "__ALL__") return true;
    const value = String(row[filterField.index] ?? "").trim().toUpperCase() ||
      `(NO ${filterLabel})`;
    return value === selectedValue;
  });
  if (!visibleRows.length) {
    els.tardinessAreaDetailNotice.textContent =
      "No absent entries match this filter.";
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }

  visibleRows.forEach((row) => {
    const tableRow = document.createElement("tr");
    const rowIndex = getStateRowIndex(row);
    const rawRow = rowIndex >= 0
      ? state.rawRows[state.rowNumbers[rowIndex] - 1] || []
      : [];
    fields.forEach((field) => {
      const cell = document.createElement("td");
      cell.textContent = formatDashboardCell(
        row[field.index],
        rawRow[field.index],
        field.label,
      );
      tableRow.appendChild(cell);
    });
    els.tardinessAreaDetailBody.appendChild(tableRow);
  });
}

function renderTardinessAreaDetails(rows) {
  const fields = [
    { label: "DATE", aliases: ["DATE"] },
    { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
    {
      label: "FULLNAME",
      aliases: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
    },
    {
      label: "SECTION BLDG",
      aliases: ["SECTION BLDG", "SECTION/BLDG", "AREA ASSIGNMENT/SECTION", "AREA"],
    },
    { label: "POSITION", aliases: ["POSITION"] },
    { label: "TIME IN", aliases: ["TIME IN"] },
    { label: "LATE PER MINUTE", aliases: ["LATE PER MINUTE"] },
    { label: "LATE RANGE", aliases: ["LATE RANGE"] },
  ].map((field) => ({
    ...field,
    index: getTardinessColumnIndex(field.aliases),
  }));
  const headerRow = document.createElement("tr");
  fields.forEach(({ label }) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headerRow.appendChild(cell);
  });
  els.tardinessAreaDetailHead.replaceChildren(headerRow);
  const missingFields = fields
    .filter((field) => field.index < 0)
    .map((field) => field.label);
  els.tardinessAreaDetailBody.replaceChildren();
  els.tardinessAreaDetailNotice.textContent = "";
  els.tardinessAreaDetailNotice.classList.add("hidden");
  if (missingFields.length) {
    els.tardinessAreaDetailNotice.textContent =
      `The area detail table needs these columns: ${missingFields.join(", ")}.`;
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }

  const selectedArea = els.tardinessAreaFilter.value;
  const areaIndex = getTardinessColumnIndex([
    "SECTION BLDG",
    "SECTION/BLDG",
    "AREA ASSIGNMENT/SECTION",
    "AREA",
  ]);
  const detailRows = rows.filter((row) => {
    if (selectedArea === "__ALL__") return true;
    const area = String(row[areaIndex] ?? "").trim().toUpperCase() || "(NO AREA)";
    return area === selectedArea;
  });
  if (!detailRows.length) {
    els.tardinessAreaDetailNotice.textContent =
      `No ${getMonitoringLabel().toLowerCase()} entries for this area.`;
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }
  detailRows.forEach((row) => {
    const tableRow = document.createElement("tr");
    const rowIndex = getStateRowIndex(row);
    const rawRow = rowIndex >= 0
      ? state.rawRows[state.rowNumbers[rowIndex] - 1] || []
      : [];
    fields.forEach((field) => {
      const cell = document.createElement("td");
      cell.textContent = formatDashboardCell(
        row[field.index],
        rawRow[field.index],
        field.label,
      );
      tableRow.appendChild(cell);
    });
    els.tardinessAreaDetailBody.appendChild(tableRow);
  });
}

function openTardinessEntryDialog() {
  if (!isTardinessSummaryDashboard()) return;
  if (!state.headers.length) {
    toast(`Load the ${getMonitoringLabel()} Monitoring sheet before adding an entry.`);
    return;
  }
  clearTimeout(state.tardinessEmployeeLookupTimer);
  state.tardinessEmployeeLookupRequest += 1;
  els.tardinessEntryForm.reset();
  const absentDashboard = isAbsentMonitoringDashboard();
  els.tardinessEntryFields
    .querySelectorAll("[data-monitoring-entry-group]")
    .forEach((group) => {
      const isActive = group.dataset.monitoringEntryGroup ===
        (absentDashboard ? "absent" : "tardiness");
      group.classList.toggle("hidden", !isActive);
      group.querySelectorAll("input, select, textarea").forEach((control) => {
        control.disabled = !isActive;
      });
    });
  const dateInput = getMonitoringEntryControl("date");
  const today = new Date();
  today.setMinutes(today.getMinutes() - today.getTimezoneOffset());
  dateInput.value = today.toISOString().slice(0, 10);
  els.tardinessEntryMessage.textContent = "";
  els.tardinessEntryMessage.classList.remove("error");
  els.tardinessEntryMessage.classList.add("hidden");
  els.tardinessEntryEyebrow.textContent =
    `${getMonitoringLabel()} monitoring`;
  els.tardinessEntryHelp.textContent = absentDashboard
    ? "MONTH is filled from DATE. Employee details are filled from MIKA."
    : "MONTH is filled from DATE. LATE RANGE is calculated from LABEL.";
  els.tardinessEntrySaveButton.disabled = false;
  els.tardinessEntrySaveButton.textContent = "Add entry";
  if (!absentDashboard) updateTardinessEntryLateRange();
  els.tardinessEntryDialog.showModal();
}

function getActiveMonitoringEntryFields() {
  const groupName = isAbsentMonitoringDashboard() ? "absent" : "tardiness";
  return els.tardinessEntryFields.querySelector(
    `[data-monitoring-entry-group="${groupName}"]`,
  );
}

function getMonitoringEntryControl(field) {
  return getActiveMonitoringEntryFields().querySelector(
    `[data-monitoring-entry-field="${field}"]`,
  );
}

function scheduleTardinessEmployeeLookup(empCode) {
  clearTimeout(state.tardinessEmployeeLookupTimer);
  const requestId = ++state.tardinessEmployeeLookupRequest;
  for (const field of ["fullname", "sectionbldg", "position"]) {
    getMonitoringEntryControl(field).value = "";
  }
  getMonitoringEntryControl("fullname").placeholder = "";
  els.tardinessEntryMessage.textContent = "";
  els.tardinessEntryMessage.classList.remove("error");
  els.tardinessEntryMessage.classList.add("hidden");
  const normalizedEmpCode = empCode.trim().toUpperCase();
  if (!normalizedEmpCode) return;
  els.tardinessEntryMessage.textContent = "Looking up employee in MIKA...";
  els.tardinessEntryMessage.classList.remove("hidden");
  state.tardinessEmployeeLookupTimer = setTimeout(
    () => lookupTardinessEmployee(normalizedEmpCode, requestId),
    450,
  );
}

function scheduleRowEmployeeLookup(control) {
  clearTimeout(state.rowEmployeeLookupTimer);
  const requestId = ++state.rowEmployeeLookupRequest;
  const fullNamePreview = els.rowFields.querySelector(
    "[data-employee-lookup-name]",
  );
  if (fullNamePreview instanceof HTMLSpanElement) {
    fullNamePreview.textContent = "";
    fullNamePreview.classList.remove("error", "success");
    fullNamePreview.classList.add("hidden");
  }
  const fullNameControl = els.rowFields.querySelector('[data-field="fullname"]');
  if (fullNameControl instanceof HTMLInputElement) {
    fullNameControl.value = "";
    fullNameControl.placeholder = "";
  }
  els.rowMessage.textContent = "";
  els.rowMessage.classList.remove("error", "success");
  els.rowMessage.classList.add("hidden");
  const empCode = control.value.trim().toUpperCase();
  if (!empCode) return;
  els.rowMessage.textContent = "Looking up employee in MIKA...";
  els.rowMessage.classList.remove("hidden");
  state.rowEmployeeLookupTimer = setTimeout(
    () => lookupRowEmployee(empCode, requestId, control),
    450,
  );
}

async function lookupRowEmployee(empCode, requestId, control) {
  const sheetName = state.sheetName;
  const spreadsheetId = state.spreadsheetId;
  try {
    const result = await api("tardinessEmployeeLookup", { sheetName, empCode });
    if (
      requestId !== state.rowEmployeeLookupRequest ||
      !els.rowDialog.open ||
      !control.isConnected ||
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      control.value.trim().toUpperCase() !== empCode
    ) return;
    const fullNameControl = els.rowFields.querySelector('[data-field="fullname"]');
    const fullNamePreview = els.rowFields.querySelector(
      "[data-employee-lookup-name]",
    );
    if (!result.found) {
      if (fullNameControl instanceof HTMLInputElement) {
        fullNameControl.placeholder = "EMPLOYEE NOT FOUND IN MIKA";
      }
      if (fullNamePreview instanceof HTMLSpanElement) {
        fullNamePreview.textContent = "EMPLOYEE NOT FOUND IN MIKA.";
        fullNamePreview.classList.add("error");
        fullNamePreview.classList.remove("success", "hidden");
        els.rowMessage.textContent = "";
        els.rowMessage.classList.add("hidden");
      } else {
        els.rowMessage.textContent = "EMPLOYEE NOT FOUND IN MIKA.";
        els.rowMessage.classList.add("error");
      }
      return;
    }
    if (!result.employee.fullname) {
      if (fullNameControl instanceof HTMLInputElement) {
        fullNameControl.placeholder = "FULL NAME IS BLANK IN MIKA";
      }
      if (fullNamePreview instanceof HTMLSpanElement) {
        fullNamePreview.textContent = "FULL NAME IS BLANK IN MIKA.";
        fullNamePreview.classList.add("error");
        fullNamePreview.classList.remove("success", "hidden");
        els.rowMessage.textContent = "";
        els.rowMessage.classList.add("hidden");
      } else {
        els.rowMessage.textContent = "FULL NAME IS BLANK IN MIKA.";
        els.rowMessage.classList.add("error");
      }
      return;
    }
    if (isManningCrossTrainingSheet()) {
      if (fullNameControl instanceof HTMLInputElement) {
        fullNameControl.value = result.employee.fullname;
      }
      if (fullNamePreview instanceof HTMLSpanElement) {
        fullNamePreview.textContent = `${result.employee.fullname} — FOUND IN MIKA`;
        fullNamePreview.classList.add("success");
        fullNamePreview.classList.remove("error", "hidden");
      }
      els.rowMessage.textContent = "";
      els.rowMessage.classList.add("hidden");
      return;
    }
    if (
      fullNameControl instanceof HTMLInputElement &&
      !fullNameControl.value.trim()
    ) {
      fullNameControl.value = result.employee.fullname || "";
    }
    if (fullNamePreview instanceof HTMLSpanElement) {
      fullNamePreview.textContent = result.employee.fullname;
      fullNamePreview.classList.add("success");
      fullNamePreview.classList.remove("error", "hidden");
      els.rowMessage.textContent = "";
      els.rowMessage.classList.add("hidden");
    } else {
      els.rowMessage.textContent = "Employee details found in MIKA.";
      els.rowMessage.classList.remove("error", "hidden");
      els.rowMessage.classList.add("success");
    }
  } catch (error) {
    if (
      requestId !== state.rowEmployeeLookupRequest ||
      !els.rowDialog.open ||
      !control.isConnected ||
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      control.value.trim().toUpperCase() !== empCode
    ) return;
    els.rowMessage.textContent =
      error.message || "Could not look up this employee in MIKA.";
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("success");
  }
}

async function lookupTardinessEmployee(empCode, requestId) {
  const sheetName = state.sheetName;
  const spreadsheetId = state.spreadsheetId;
  try {
    const result = await api("tardinessEmployeeLookup", { sheetName, empCode });
    const currentEmpCode = getMonitoringEntryControl("empcode").value
      .trim().toUpperCase();
    if (
      requestId !== state.tardinessEmployeeLookupRequest ||
      !els.tardinessEntryDialog.open ||
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      currentEmpCode !== empCode
    ) return;
    if (!result.found) {
      getMonitoringEntryControl("fullname").placeholder =
        "EMPLOYEE NOT FOUND IN MIKA";
      els.tardinessEntryMessage.textContent =
        "EMPLOYEE NOT FOUND IN MIKA.";
      els.tardinessEntryMessage.classList.add("error");
      return;
    }
    for (const field of ["fullname", "sectionbldg", "position"]) {
      getMonitoringEntryControl(field).value = result.employee[field] || "";
    }
    els.tardinessEntryMessage.textContent = result.missingFields?.length
      ? `FULLNAME filled. MIKA has no value for ${result.missingFields.join(" and ")}.`
      : "Employee details filled from MIKA.";
    els.tardinessEntryMessage.classList.toggle(
      "error",
      Boolean(result.missingFields?.length),
    );
  } catch (error) {
    const currentEmpCode = getMonitoringEntryControl("empcode").value
      .trim().toUpperCase();
    if (
      requestId !== state.tardinessEmployeeLookupRequest ||
      !els.tardinessEntryDialog.open ||
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      currentEmpCode !== empCode
    ) return;
    els.tardinessEntryMessage.textContent =
      error.message || "Could not look up this employee in MIKA.";
    els.tardinessEntryMessage.classList.add("error");
  }
}

function updateTardinessEntryLateRange() {
  const labelInput = getMonitoringEntryControl("label");
  els.tardinessEntryLateRange.value =
    getTardinessLateRange(labelInput.value) || "—";
}

function formatTardinessTime(value) {
  const match = /^(\d{2}):(\d{2})$/.exec(value);
  if (!match) return value;
  const hours = Number(match[1]);
  const meridiem = hours >= 12 ? "PM" : "AM";
  const displayHours = hours % 12 || 12;
  return `${displayHours}:${match[2]} ${meridiem}`;
}

async function saveTardinessEntry(event) {
  event.preventDefault();
  if (state.savingTardinessEntry) return;
  const changes = Array.from(
    getActiveMonitoringEntryFields().querySelectorAll(
      "[data-monitoring-entry-field]",
    ),
  ).map((control) => ({
    field: control.dataset.monitoringEntryField,
    value: control.type === "date"
      ? control.value
      : control.type === "time"
      ? formatTardinessTime(control.value)
      : control.value.toUpperCase(),
  }));
  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const dataLoadId = state.dataLoadId;
  state.savingTardinessEntry = true;
  els.tardinessEntrySaveButton.disabled = true;
  els.tardinessEntryCancelButton.disabled = true;
  els.tardinessEntryCloseButton.disabled = true;
  els.tardinessEntrySaveButton.textContent = "Saving...";
  els.tardinessEntryMessage.textContent = "";
  els.tardinessEntryMessage.classList.remove("error");
  updateRefreshButton();
  try {
    await api(
      isAbsentMonitoringDashboard() ? "absentRowAppend" : "tardinessRowAppend",
      { sheetName, changes },
    );
    const refreshed = await loadSheetData(dataLoadId);
    els.tardinessEntryDialog.close();
    const monitoringLabel = getMonitoringLabel();
    toast(refreshed
      ? `${monitoringLabel} entry added.`
      : `${monitoringLabel} entry saved, but the table could not refresh. Use Refresh to reload it.`);
  } catch (error) {
    els.tardinessEntryMessage.textContent =
      error.message || `Could not add this ${getMonitoringLabel().toLowerCase()} entry.`;
    els.tardinessEntryMessage.classList.add("error");
  } finally {
    state.savingTardinessEntry = false;
    els.tardinessEntrySaveButton.disabled = false;
    els.tardinessEntryCancelButton.disabled = false;
    els.tardinessEntryCloseButton.disabled = false;
    els.tardinessEntrySaveButton.textContent = "Add entry";
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

function updateMomSummary(rows) {
  const indexes = getMomEditableColumnIndexes();
  const concerns = indexes
    ? rows.filter((row) => String(row[indexes[1]] ?? "").trim())
    : [];
  const counts = { pending: 0, ongoing: 0, done: 0 };
  if (indexes) {
    concerns.forEach((row) => {
      const status = String(row[indexes[5]] ?? "").trim().toLowerCase();
      if (Object.prototype.hasOwnProperty.call(counts, status)) {
        counts[status] += 1;
      }
    });
  }
  const total = concerns.length;
  const pendingPercent = total ? Math.round(counts.pending / total * 100) : 0;
  const ongoingPercent = total ? Math.round(counts.ongoing / total * 100) : 0;
  const accomplishment = total ? Math.round(counts.done / total * 100) : 0;
  els.momSummaryTotal.textContent = String(total);
  els.momSummaryPending.textContent = String(counts.pending);
  els.momSummaryPendingPercent.textContent = `${pendingPercent}%`;
  els.momSummaryOngoing.textContent = String(counts.ongoing);
  els.momSummaryOngoingPercent.textContent = `${ongoingPercent}%`;
  els.momSummaryDone.textContent = String(counts.done);
  els.momSummaryAccomplishment.textContent = `${accomplishment}%`;
}

function updateSilYearOptions() {
  const isReportsSil = isReportsSilSheet();
  if (!isSilMasterlistSheet() && !isReportsSil) return;
  const yearSelect = isReportsSil ? els.reportsSilYearSelect : els.silYearSelect;
  const dateColumn = getSilColumns().find((column) =>
    column.label === "DATE HIRED"
  );
  const previousYear = yearSelect.value;
  const hireYears = new Set();
  if (dateColumn && dateColumn.index >= 0) {
    state.rows.forEach((row, index) => {
      const rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const date = parseDashboardDate(
        row[dateColumn.index],
        rawRow[dateColumn.index],
      );
      if (date) hireYears.add(date.getUTCFullYear());
    });
  }
  const years = new Set();
  if (hireYears.size) {
    const firstAnniversaryYear = Math.min(...hireYears) + 1;
    const lastAnniversaryYear = new Date().getFullYear();
    for (let year = firstAnniversaryYear; year <= lastAnniversaryYear; year++) {
      years.add(year);
    }
  }
  yearSelect.replaceChildren(new Option("All years", ""));
  [...years].sort((a, b) => b - a).forEach((year) => {
    yearSelect.add(new Option(String(year), String(year)));
  });
  yearSelect.value = years.has(Number(previousYear)) ? previousYear : "";
}

function renderReportsSilChart(rows) {
  const rateColumn = getSilColumns().find((column) => column.label === "RATE");
  const dateColumn = getSilColumns().find((column) => column.label === "DATE HIRED");
  const selectedMonth = Number(els.reportsSilMonthSelect.value) || 0;
  const months = selectedMonth
    ? [selectedMonth]
    : Array.from({ length: 12 }, (_, index) => index + 1);
  const monthlyCents = new Map(months.map((month) => [month, 0]));
  const monthlyHC = new Map(months.map((month) => [month, 0]));
  if (rateColumn?.index >= 0 && dateColumn?.index >= 0) {
    rows.forEach((row) => {
      const rowIndex = getStateRowIndex(row);
      if (rowIndex < 0) return;
      const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
      const hireDate = parseDashboardDate(
        row[dateColumn.index],
        rawRow[dateColumn.index],
      );
      if (!hireDate) return;
      const month = hireDate.getUTCMonth() + 1;
      if (!monthlyCents.has(month)) return;
      const amount = getSilAmountValue(
        row[rateColumn.index],
        rawRow[rateColumn.index],
      );
      if (amount === null) return;
      monthlyHC.set(month, monthlyHC.get(month) + 1);
      monthlyCents.set(month, monthlyCents.get(month) + Math.round(amount * 100));
    });
  }

  if (!dateColumn || dateColumn.index < 0) {
    els.reportsSilChartNotice.textContent = "The DATE HIRED column was not found.";
  } else if (!rateColumn || rateColumn.index < 0) {
    els.reportsSilChartNotice.textContent = "The RATE column was not found.";
  } else if (!rows.length) {
    els.reportsSilChartNotice.textContent = "No employees match the selected filters.";
  }
  els.reportsSilChartNotice.classList.toggle(
    "hidden",
    Boolean(dateColumn?.index >= 0 && rateColumn?.index >= 0 && rows.length),
  );

  const chart = els.reportsSilChart;
  chart.replaceChildren();
  const width = 960;
  const left = 112;
  const right = 170;
  const top = 25;
  const rowHeight = 33;
  const plotBottom = top + months.length * rowHeight;
  const height = Math.max(130, plotBottom + 32);
  const plotWidth = width - left - right;
  const values = [...monthlyCents.values()];
  const minAmount = Math.min(0, ...values);
  const maxAmount = Math.max(0, ...values);
  const amountRange = maxAmount - minAmount || 100;
  const zeroX = left + ((0 - minAmount) / amountRange) * plotWidth;
  const namespace = "http://www.w3.org/2000/svg";
  const makeElement = (name, attributes, text) => {
    const element = document.createElementNS(namespace, name);
    Object.entries(attributes).forEach(([key, value]) => {
      element.setAttribute(key, String(value));
    });
    if (text !== undefined) element.textContent = text;
    return element;
  };
  const axisFormat = new Intl.NumberFormat("en-US", { maximumFractionDigits: 0 });
  const amountFormat = new Intl.NumberFormat("en-US", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });

  chart.setAttribute("viewBox", `0 0 ${width} ${height}`);
  chart.setAttribute("aria-label", `Monthly SIL amount chart for ${els.reportsSilYearSelect.value || "all years"}`);
  chart.setAttribute("preserveAspectRatio", "xMinYMin meet");
  chart.append(
    makeElement("text", {
      x: width - right + 8,
      y: 15,
      class: "reports-sil-chart-column-heading",
    }, "AMOUNT"),
    makeElement("text", {
      x: width - 18,
      y: 15,
      "text-anchor": "end",
      class: "reports-sil-chart-column-heading",
    }, "TOTAL HC"),
  );

  for (let tick = 0; tick <= 4; tick += 1) {
    const x = left + (plotWidth * tick) / 4;
    const amount = minAmount + (amountRange * tick) / 4;
    chart.append(
      makeElement("line", {
        x1: x,
        y1: top,
        x2: x,
        y2: plotBottom,
        class: x === zeroX ? "reports-sil-chart-zero" : "reports-sil-chart-grid",
      }),
      makeElement("text", {
        x,
        y: plotBottom + 20,
        "text-anchor": "middle",
        class: "reports-sil-chart-axis-label",
      }, axisFormat.format(amount / 100)),
    );
  }

  months.forEach((month, index) => {
    const amount = monthlyCents.get(month);
    const y = top + index * rowHeight + 6;
    const amountX = left + ((amount - minAmount) / amountRange) * plotWidth;
    const barX = Math.min(zeroX, amountX);
    const barWidth = Math.abs(amountX - zeroX);
    const monthName = DASHBOARD_MONTH_NAMES[month - 1];
    chart.append(
      makeElement("text", {
        x: 14,
        y: y + 15,
        class: "reports-sil-chart-month",
      }, `${monthName[0].toUpperCase()}${monthName.slice(1)}`),
    );
    if (barWidth > 0) {
      chart.append(makeElement("rect", {
        x: barX,
        y,
        width: barWidth,
        height: 20,
        rx: 4,
        class: "reports-sil-chart-bar",
      }));
    }
    chart.append(makeElement("text", {
      x: width - right + 12,
      y: y + 15,
      class: "reports-sil-chart-amount",
    }, amountFormat.format(amount / 100)));
    chart.append(makeElement("text", {
      x: width - 18,
      y: y + 15,
      "text-anchor": "end",
      class: "reports-sil-chart-hc",
    }, String(monthlyHC.get(month))));
  });
}

function updateSilReportTotal(rows) {
  const total = calculateSilReportTotal(rows);
  els.silTotalAmount.textContent = new Intl.NumberFormat("en-US", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }).format(total);
}

function calculateSilReportTotal(rows) {
  const rateColumn = getSilColumns().find((column) => column.label === "RATE");
  let totalCents = 0;
  if (rateColumn && rateColumn.index >= 0) {
    rows.forEach((row) => {
      const rowIndex = getStateRowIndex(row);
      if (rowIndex < 0) return;
      const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
      const amount = getSilAmountValue(row[rateColumn.index], rawRow[rateColumn.index]);
      if (amount !== null) totalCents += Math.round(amount * 100);
    });
  }
  return totalCents / 100;
}

function filteredRows() {
  const isReportsSil = isReportsSilSheet();
  const isSummaryReport = isReportsMainFileReportSheet();
  const isAttendance = isAttendanceDashboard();
  const isMomDashboard = dashboardKey(state.activeDashboard) === "dashboard 1";
  const selectedMomDate = isMomDashboard ? els.momWeekFilter.value : "";
  const momDateIndex = selectedMomDate
    ? getMomDateColumnIndex()
    : -1;
  const term = isReportsSil || isSummaryReport || isMomDashboard
    ? ""
    : els.searchInput.value.trim().toLowerCase();
  const sectionFilterIndex = getSectionFilterColumnIndex();
  const selectedSection = sectionFilterIndex >= 0
    ? els.sectionFilterSelect.value.trim().toLowerCase()
    : "";
  const isSilReport = isSilMasterlistSheet() || isReportsSil;
  const monthSelect = isReportsSil ? els.reportsSilMonthSelect : els.silMonthSelect;
  const yearSelect = isReportsSil ? els.reportsSilYearSelect : els.silYearSelect;
  const selectedMonth = isSilReport ? Number(monthSelect.value) || 0 : 0;
  const selectedYear = isSilReport ? Number(yearSelect.value) || 0 : 0;
  const anniversaryYear = selectedYear || (
    isSilReport && selectedMonth ? new Date().getFullYear() : 0
  );
  const now = new Date();
  const today = createUtcDate(
    now.getFullYear(),
    now.getMonth() + 1,
    now.getDate(),
  );
  const hireDateIndex = isSilReport
    ? getSilColumns().find((column) => column.label === "DATE HIRED")?.index ?? -1
    : -1;
  let currentMomDate = "";
  const rows = state.rows.filter((row, index) => {
    let rawRow;
    if (selectedMomDate && momDateIndex >= 0) {
      rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const dateCellValue = String(row[momDateIndex] ?? "").trim() ||
        String(rawRow[momDateIndex] ?? "").trim();
      if (dateCellValue) {
        currentMomDate = getMomDateForRow(row, index, momDateIndex);
      }
    }
    if (term && !row.some((cell) => String(cell ?? "").toLowerCase().includes(term))) {
      return false;
    }
    if (
      selectedSection &&
      getDisplayedAreaAssignment(row, sectionFilterIndex)
        .trim()
        .toLowerCase() !== selectedSection
    ) {
      return false;
    }
    if (selectedMomDate) {
      if (momDateIndex < 0) return false;
      if (currentMomDate !== selectedMomDate) return false;
    }
    if (selectedMonth || anniversaryYear) {
      if (hireDateIndex < 0) return false;
      const rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const hireDate = parseDashboardDate(row[hireDateIndex], rawRow[hireDateIndex]);
      if (!hireDate) return false;
      const hireMonth = hireDate.getUTCMonth() + 1;
      if (selectedMonth && hireMonth !== selectedMonth) return false;
      if (anniversaryYear) {
        if (hireDate.getUTCFullYear() >= anniversaryYear) return false;
        const anniversaryDate = getSilAnniversaryDate(hireDate, anniversaryYear);
        if (!anniversaryDate || anniversaryDate > today) return false;
      }
    }
    return true;
  });
  if (isAttendance) {
    const fullNameIndex = getAttendanceMasterlistColumns()
      .find((column) => column.label === "FULL NAME")?.index ?? -1;
    rows.sort((a, b) =>
      String(a[fullNameIndex] ?? "").trim().localeCompare(
        String(b[fullNameIndex] ?? "").trim(),
        undefined,
        { sensitivity: "base" },
      )
    );
  }
  return rows;
}

function getMomRowGroups() {
  const dateIndex = getMomDateColumnIndex();
  const groups = new Map();
  if (dateIndex < 0) return groups;
  let currentGroup = null;
  let nextGroupId = 0;
  state.rows.forEach((row, rowIndex) => {
    if (
      state.momCurrentMeetingStartRowNumber &&
      state.rowNumbers[rowIndex] >= state.momCurrentMeetingStartRowNumber
    ) {
      currentGroup = null;
      return;
    }
    const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
    const dateWeekValue = String(row[dateIndex] ?? "").trim() ||
      String(rawRow[dateIndex] ?? "").trim();
    if (
      dateWeekValue &&
      (!currentGroup || currentGroup.value !== dateWeekValue)
    ) {
      currentGroup = {
        id: nextGroupId++,
        startRowIndex: rowIndex,
        value: dateWeekValue,
      };
    }
    if (currentGroup) groups.set(rowIndex, currentGroup);
  });
  return groups;
}

function renderTable() {
  const isMemberReport = isReportsMasterlistMemberSheet();
  const isMasterlistSummary =
    state.masterlistSummaryOpen && isMasterlistTemplateSheet();
  const isMasterlistAttrition =
    state.masterlistAttritionOpen && isMasterlistTemplateSheet();
  const isReportsSil = isReportsSilSheet();
  const isSummaryReport = isReportsMainFileReportSheet();
  const isMom = dashboardKey(state.activeDashboard) === "dashboard 1";
  const isIdr = isIdrSheet();
  els.idrDashboardSummaries.classList.toggle("hidden", !isIdr);
  if (isIdr) renderIdrDashboardSummaries();
  els.tableSearchWrap.classList.toggle("hidden", isSummaryReport || isMom);
  els.summaryReportButton.classList.toggle("hidden", !isSummaryReport);
  els.tableCard.classList.toggle("reports-summary-table-card", isSummaryReport);
  els.tableCard.classList.toggle(
    "plantilla-cross-training-table",
    isManningCrossTrainingSheet(),
  );
  updateMemberReportVisibility();
  if (isMemberReport || isMasterlistSummary) {
    updateDashboardStats([]);
    renderMemberReport();
    return;
  }
  if (isMasterlistAttrition) {
    updateDashboardStats([]);
    renderMasterlistAttrition();
    return;
  }
  if (isReportsSil) {
    updateDashboardStats(filteredRows());
    return;
  }

  const filtered = filteredRows();
  const rows = isMom
    ? filtered.filter((row) => {
      const rowIndex = getStateRowIndex(row);
      return rowIndex >= 0 &&
        (!state.momCurrentMeetingStartRowNumber ||
          state.rowNumbers[rowIndex] < state.momCurrentMeetingStartRowNumber);
    })
    : filtered;
  const currentMeetingRows = isMom && state.momCurrentMeetingStartRowNumber
    ? state.rows.filter((row, index) =>
      state.rowNumbers[index] > state.momCurrentMeetingStartRowNumber
    )
    : [];
  const visibleColumns = getVisibleColumns();
  const momEditableIndexes = new Set(
    isMom ? getMomEditableColumnIndexes() || [] : [],
  );
  const momDateIndex = isMom ? getMomDateColumnIndex() : -1;
  const momRowGroups = isMom ? getMomRowGroups() : new Map();
  const momGroupVisibleCounts = new Map();
  rows.forEach((row) => {
    const rowIndex = getStateRowIndex(row);
    const group = momRowGroups.get(rowIndex);
    if (group) {
      momGroupVisibleCounts.set(
        group.id,
        (momGroupVisibleCounts.get(group.id) || 0) + 1,
      );
    }
  });
  const renderedMomGroups = new Set();
  updateDashboardStats(isMom ? filtered : rows);

  els.tableHead.innerHTML = "";
  els.tableBody.innerHTML = "";
  const tableBodyFragment = document.createDocumentFragment();
  if (isSummaryReport) renderSummaryReport(rows);

  if (!state.headers.length) {
    els.emptyState.classList.remove("hidden");
    els.emptyState.querySelector("h2").textContent = "No header row found";
    els.emptyState.querySelector("p").textContent = "Could not find at least two distinct column labels in the first 50 rows.";
    els.searchInput.disabled = true;
    updateCrudControls();
    renderMomCurrentMeeting([]);
    return;
  }

  els.emptyState.classList.add("hidden");
  els.searchInput.disabled = false;
  updateCrudControls();
  const canEdit = canEditManningRows();
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  const showDetails = isEmployeeSummarySheet() || isTardinessSummaryDashboard() ||
    isIdrSheet() || isLeaveMonitoring;
  const showActions = canEdit || showDetails;
  const isAttendance = isAttendanceDashboard();
  const attendanceDateGroups = isAttendanceGroupedDateSheet()
    ? getAttendanceVisibleDateGroups()
    : [];
  const hasGroupedAttendanceHeaders = attendanceDateGroups.length > 0;
  const attendanceDateColumns = isAttendance
    ? getAttendanceVisibleDateColumns()
    : [];
  const attendanceColumns = new Set(
    attendanceDateColumns.map((column) => column.index),
  );
  const attendanceDateColumnsByIndex = new Map(
    attendanceDateColumns.map((column) => [column.index, column]),
  );
  const attendanceMappedColumns = isAttendance
    ? getAttendanceMasterlistColumns()
    : [];
  const fullNameIndex = attendanceMappedColumns.find((column) =>
    column.label === "FULL NAME"
  )?.index ?? -1;
  const empCodeIndex = attendanceMappedColumns.find((column) =>
    column.label === "EMPCODE"
  )?.index ?? -1;
  const shiftIndex = attendanceMappedColumns.find((column) =>
    column.label === "SHIFT"
  )?.index ?? -1;
  const attendanceEmpCodeCounts = new Map();
  if (empCodeIndex >= 0) {
    state.rows.forEach((row) => {
      const empCode = String(row[empCodeIndex] ?? "").trim().toUpperCase();
      if (empCode) {
        attendanceEmpCodeCounts.set(
          empCode,
          (attendanceEmpCodeCounts.get(empCode) || 0) + 1,
        );
      }
    });
  }
  const headRow = document.createElement("tr");
  const rawHeaderRow = state.rawRows[state.headerRowNumber - 1] || [];
  if (hasGroupedAttendanceHeaders) {
    const subheaderRow = document.createElement("tr");
    const baseColumns = getMappedColumns(ATTENDANCE_MASTERLIST_COLUMNS)
      .filter((column) => column.index >= 0);
    baseColumns.forEach(({ label }) => {
      const th = document.createElement("th");
      th.textContent = label;
      th.rowSpan = 2;
      headRow.appendChild(th);
    });
    attendanceDateGroups.forEach((group) => {
      const th = document.createElement("th");
      th.className = "attendance-date-group-header";
      th.colSpan = group.columns.length;
      th.textContent = formatAttendanceDateHeader(
        group.label,
        group.rawValue,
      );
      headRow.appendChild(th);
      group.columns.forEach((column, subcolumnIndex) => {
        const subheader = document.createElement("th");
        subheader.className = "attendance-date-subheader";
        if (subcolumnIndex === 0) {
          subheader.classList.add("attendance-date-subheader-start");
        } else if (subcolumnIndex === group.columns.length - 1) {
          subheader.classList.add("attendance-date-subheader-end");
        }
        subheader.textContent = column.fieldLabel;
        subheaderRow.appendChild(subheader);
      });
    });
    if (showActions) {
      const actionHead = document.createElement("th");
      actionHead.textContent = isMasterlistDashboard()
        ? "ACTIONS"
        : isTardinessSummaryDashboard()
        ? "ACTIONS"
        : "Actions";
      actionHead.className = "actions";
      actionHead.rowSpan = 2;
      headRow.appendChild(actionHead);
    }
    els.tableHead.append(headRow, subheaderRow);
  } else {
    visibleColumns.forEach(({ index, label }) => {
      const th = document.createElement("th");
      th.textContent = formatDashboardDateLabel(label, rawHeaderRow[index]);
      headRow.appendChild(th);
    });
    if (showActions) {
      const actionHead = document.createElement("th");
      actionHead.textContent = isMasterlistDashboard()
        ? "ACTIONS"
        : isTardinessSummaryDashboard()
        ? "ACTIONS"
        : "Actions";
      actionHead.className = "actions";
      headRow.appendChild(actionHead);
    }
    els.tableHead.appendChild(headRow);
  }

  rows.forEach((row) => {
    const realIndex = getStateRowIndex(row);
    const rawRow = state.rawRows[state.rowNumbers[realIndex] - 1] || [];
    const tr = document.createElement("tr");
    visibleColumns.forEach(({ index, calculation, label }) => {
      const momGroup = isMom && index === momDateIndex
        ? momRowGroups.get(realIndex)
        : null;
      if (momGroup && renderedMomGroups.has(momGroup.id)) return;
      const td = document.createElement("td");
      if (momGroup) {
        renderedMomGroups.add(momGroup.id);
        td.rowSpan = momGroupVisibleCounts.get(momGroup.id) || 1;
      }
      const isShiftCell = isAttendance && index === shiftIndex;
      const isAttendanceDateCell = isAttendance && attendanceColumns.has(index);
      const attendanceDateColumn = attendanceDateColumnsByIndex.get(index);
      const attendanceField = attendanceDateColumn?.field || "astat";
      const isAttendanceStatusCell = isAttendanceDateCell &&
        attendanceField === "astat";
      if (isAttendanceDateCell) {
        td.classList.add("attendance-date-cell");
        if (attendanceField === "astat") {
          td.classList.add("attendance-date-cell-start");
        } else if (attendanceField === "remarks") {
          td.classList.add("attendance-date-cell-end");
        }
      }
      if (isShiftCell || isAttendanceStatusCell) {
        const select = document.createElement("select");
        const value = String(row[index] ?? "");
        const employeeName = String(row[fullNameIndex] ?? "").trim();
        const empCode = String(row[empCodeIndex] ?? "").trim();
        const isUniqueEmpCode = Boolean(empCode) &&
          attendanceEmpCodeCounts.get(empCode.toUpperCase()) === 1;
        const dateLabel = attendanceDateColumn
          ? formatAttendanceDateHeader(
            attendanceDateColumn.label,
            attendanceDateColumn.rawValue,
          )
          : "";
        const fieldLabel = attendanceDateColumn?.fieldLabel || "A.STAT";
        select.className = "attendance-category-select";
        select.disabled = !isUniqueEmpCode;
        td.classList.add("attendance-editable-cell");
        select.setAttribute(
          "aria-label",
          `${isShiftCell ? "Shift" : `${dateLabel} ${fieldLabel}`}${employeeName ? ` for ${employeeName}` : ""}`,
        );
        select.title = isUniqueEmpCode
          ? `${employeeName ? `${employeeName} — ` : ""}${isShiftCell ? "SHIFT" : `${dateLabel} — ${fieldLabel}`}`
          : "Cannot edit: EMPCODE is missing or not unique.";
        select.dataset.savedValue = value;
        const emptyOption = document.createElement("option");
        emptyOption.value = "";
        emptyOption.hidden = true;
        select.appendChild(emptyOption);
        const dropdownField = isShiftCell ? "shift" : "attendancecategory";
        const options = getDashboardDropdownOptionValues(
          dropdownField,
          isShiftCell
            ? ATTENDANCE_SHIFT_OPTIONS
            : ATTENDANCE_CELL_CATEGORIES,
        );
        options.forEach((category) => {
          const option = document.createElement("option");
          option.value = category;
          option.textContent = category;
          select.appendChild(option);
        });
        if (value && !options.includes(value)) {
          const currentOption = document.createElement("option");
          currentOption.value = value;
          currentOption.textContent = value;
          currentOption.selected = true;
          select.appendChild(currentOption);
        } else {
          select.value = value;
        }
        select.addEventListener("change", () =>
          saveAttendanceCell(
            select,
            empCode,
            index,
            dateLabel,
            attendanceDateColumn?.isoDate || "",
            isShiftCell ? "shift" : attendanceField,
          )
        );
        td.appendChild(addDropdownOptionEditor(
          select,
          dropdownField,
          isShiftCell ? "SHIFT" : fieldLabel,
        ));
      } else if (isAttendanceDateCell) {
        const input = document.createElement("input");
        const value = String(row[index] ?? "");
        const employeeName = String(row[fullNameIndex] ?? "").trim();
        const empCode = String(row[empCodeIndex] ?? "").trim();
        const isUniqueEmpCode = Boolean(empCode) &&
          attendanceEmpCodeCounts.get(empCode.toUpperCase()) === 1;
        const dateLabel = formatAttendanceDateHeader(
          attendanceDateColumn.label,
          attendanceDateColumn.rawValue,
        );
        const fieldLabel = attendanceDateColumn.fieldLabel;
        input.type = "text";
        input.className = `attendance-text-input attendance-${attendanceField}`;
        input.value = value;
        input.maxLength = 5000;
        input.disabled = !isUniqueEmpCode;
        input.dataset.savedValue = value;
        input.value = value.toUpperCase();
        input.addEventListener("input", () => {
          input.value = input.value.toUpperCase();
        });
        input.setAttribute(
          "aria-label",
          `${dateLabel} ${fieldLabel}${employeeName ? ` for ${employeeName}` : ""}`,
        );
        input.title = isUniqueEmpCode
          ? `${employeeName ? `${employeeName} — ` : ""}${dateLabel} — ${fieldLabel}`
          : "Cannot edit: EMPCODE is missing or not unique.";
        td.classList.add("attendance-editable-cell");
        input.addEventListener("change", () =>
          saveAttendanceCell(
            input,
            empCode,
            index,
            dateLabel,
            attendanceDateColumn.isoDate,
            attendanceField,
          )
        );
        td.appendChild(input);
      } else if (isMom && momEditableIndexes.has(index)) {
        const cellRowIndex = momGroup?.startRowIndex ?? realIndex;
        const cellRow = state.rows[cellRowIndex];
        const cellRawRow = state.rawRows[state.rowNumbers[cellRowIndex] - 1] || [];
        const value = String(cellRow[index] ?? "");
        const displayValue = formatDashboardCell(
          value,
          cellRawRow[index],
          state.headers[index],
        );
        showMomCellDisplay(
          td,
          index,
          displayValue,
          cellRowIndex,
          null,
          label || state.headers[index],
          value,
        );
      } else {
        const isCrossTrainingLookupField = isManningCrossTrainingSheet() &&
          ["areaassignmentsection", "position"].includes(normalizeHeader(label));
        td.textContent = isCrossTrainingLookupField
          ? getDisplayedCrossTrainingFieldValue(
            row,
            index,
            normalizeHeader(label),
          )
          : calculation === "sil-amount"
          ? calculateSilAmount(row[index], rawRow[index])
          : formatDashboardCell(row[index], rawRow[index], state.headers[index]);
        td.title = td.textContent;
      }
      tr.appendChild(td);
    });
    if (showActions) {
      const actions = document.createElement("td");
      actions.className = "actions";
      if (showDetails) {
        const detailsButton = document.createElement("button");
        detailsButton.className = "row-action";
        detailsButton.type = "button";
        detailsButton.title = "View details";
        detailsButton.setAttribute("aria-label", "View row details");
        detailsButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="4.5" y="4.5" width="15" height="15" rx="2"/><path d="M9 9h6M9 12h6M9 15h4"/></svg>`;
        detailsButton.addEventListener("click", () => openDetailsDrawer(realIndex));
        actions.appendChild(detailsButton);
      }
      if (isMasterlistTemplateSheet()) {
        const editButton = document.createElement("button");
        editButton.className = "row-action";
        editButton.type = "button";
        editButton.title = "Edit Masterlist entry";
        editButton.setAttribute("aria-label", "Edit Masterlist entry");
        editButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg>`;
        editButton.addEventListener("click", () => openRowDialog(realIndex));
        actions.appendChild(editButton);

        const inactiveEditButton = document.createElement("button");
        inactiveEditButton.className = "row-action inactive-edit";
        inactiveEditButton.type = "button";
        inactiveEditButton.title = "Edit inactive details";
        inactiveEditButton.setAttribute("aria-label", "Edit inactive details");
        inactiveEditButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 3h8l4 4v14H6z"/><path d="M14 3v5h5"/><path d="m9 15 2 2 4-4"/></svg>`;
        inactiveEditButton.addEventListener("click", () =>
          openRowDialog(realIndex, "inactive")
        );
        actions.appendChild(inactiveEditButton);
      }
      if (isTardinessSummaryDashboard()) {
        const editButton = document.createElement("button");
        editButton.className = "row-action";
        editButton.type = "button";
        editButton.title = `Edit ${getMonitoringLabel().toLowerCase()} details`;
        editButton.setAttribute(
          "aria-label",
          `Edit ${getMonitoringLabel().toLowerCase()} details`,
        );
        editButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg>`;
        editButton.addEventListener("click", () =>
          openTardinessEditDrawer(realIndex)
        );
        actions.appendChild(editButton);
      }
      if (canEdit) {
        const editButton = document.createElement("button");
        editButton.className = "row-action";
        editButton.type = "button";
        editButton.title = "Edit row";
        editButton.setAttribute("aria-label", "Edit row");
        editButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg>`;
        editButton.addEventListener("click", () => openRowDialog(realIndex));
        actions.appendChild(editButton);

        const deleteButton = document.createElement("button");
        deleteButton.className = "row-action delete";
        deleteButton.type = "button";
        deleteButton.title = "Delete row";
        deleteButton.setAttribute("aria-label", "Delete row");
        deleteButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16"/><path d="M10 11v6M14 11v6"/><path d="m6 7 1 14h10l1-14M9 7V4h6v3"/></svg>`;
        deleteButton.addEventListener("click", () => deleteRow(realIndex));
        actions.appendChild(deleteButton);
      }
      tr.appendChild(actions);
    }
    tableBodyFragment.appendChild(tr);
  });
  els.tableBody.replaceChildren(tableBodyFragment);
  renderMomCurrentMeeting(currentMeetingRows);
}

function createMomCellEditor(columnIndex, value) {
  const header = normalizeHeader(state.headers[columnIndex]);
  const isStatus = header === "statusremarks";
  const isImplementationDate = header === "dateofimplementation";
  const editorValue = isStatus ? String(value ?? "").toUpperCase() : value;
  const editor = isStatus
    ? document.createElement("select")
    : isImplementationDate
    ? document.createElement("input")
    : document.createElement("textarea");
  if (isImplementationDate) editor.type = "date";
  editor.className = isStatus
    ? "mom-cell-editor mom-status-select"
    : "mom-cell-editor";
  editor.setAttribute("aria-label", state.headers[columnIndex]);
  if (isStatus) {
    const statusOptions = getDashboardDropdownOptionValues(
      "statusremarks",
      MOM_STATUS_OPTIONS,
    );
    const emptyOption = document.createElement("option");
    emptyOption.value = "";
    emptyOption.textContent = "Select";
    editor.appendChild(emptyOption);
    statusOptions.forEach((status) => {
      const option = document.createElement("option");
      option.value = status;
      option.textContent = status;
      editor.appendChild(option);
    });
    if (editorValue && !statusOptions.includes(editorValue)) {
      const option = document.createElement("option");
      option.value = editorValue;
      option.textContent = editorValue;
      editor.appendChild(option);
    }
  }
  editor.value = editorValue;
  editor.dataset.savedValue = editorValue;
  editor.disabled = state.savingMomRows;
  if (isImplementationDate) {
    attachFormattedDatePicker(editor, state.headers[columnIndex]);
  }
  if (editor instanceof HTMLTextAreaElement) {
    editor.rows = 1;
    requestAnimationFrame(() => {
      if (editor.isConnected) fitMomTextarea(editor);
    });
  }
  return editor;
}

function fitMomTextarea(editor) {
  editor.style.height = "auto";
  editor.style.height = `${Math.min(editor.scrollHeight, 72)}px`;
}

function showMomCellDisplay(
  td,
  columnIndex,
  value,
  savedRowIndex = null,
  draft = null,
  label = state.headers[columnIndex],
  editValue = value,
) {
  const display = document.createElement("button");
  display.className = "mom-cell-display";
  display.type = "button";
  const isEmptyDraft = savedRowIndex === null && draft &&
    !String(value ?? "").trim();
  display.textContent = isEmptyDraft ? "Click to add" : String(value ?? "");
  if (isEmptyDraft) display.classList.add("mom-cell-display-placeholder");
  display.title = "Click to edit";
  display.setAttribute(
    "aria-label",
    `Edit ${label}${value ? `: ${value}` : " (blank)"}`,
  );
  display.addEventListener("click", () => {
    const header = normalizeHeader(state.headers[columnIndex]);
    const isStatus = header === "statusremarks";
    const isImplementationDate = header === "dateofimplementation";
    let editorValue = editValue;
    if (isImplementationDate) {
      const rawRow = savedRowIndex === null
        ? null
        : state.rawRows[state.rowNumbers[savedRowIndex] - 1] || null;
      const rawValue = rawRow?.[columnIndex];
      editorValue = momDateInputValue(
        editValue,
        rawValue === undefined || rawValue === null || rawValue === ""
          ? editValue
          : rawValue,
      );
    }
    const editor = createMomCellEditor(columnIndex, editorValue);
    if (editor instanceof HTMLTextAreaElement) {
      editor.addEventListener("input", () => fitMomTextarea(editor));
    }
    if (savedRowIndex !== null) {
      if (isStatus) {
        editor.addEventListener("change", () =>
          saveMomCell(editor, savedRowIndex, columnIndex)
        );
        editor.addEventListener("blur", () => {
          if (editor.value === editor.dataset.savedValue) {
            showMomCellDisplay(
              td,
              columnIndex,
              value,
              savedRowIndex,
              null,
              label,
              editValue,
            );
          }
        });
      } else {
        if (isImplementationDate) {
          editor.addEventListener("change", () =>
            saveMomCell(editor, savedRowIndex, columnIndex)
          );
        } else {
          editor.addEventListener("blur", () =>
            saveMomCell(editor, savedRowIndex, columnIndex)
          );
        }
      }
    } else {
      let committed = false;
      const commitDraft = () => {
        if (committed) return;
        committed = true;
        const value = isImplementationDate
          ? editor.value
          : editor.value.toUpperCase();
        editor.value = value;
        draft.values[columnIndex] = value;
        updateMomSaveButton();
        showMomCellDisplay(
          td,
          columnIndex,
          formatDashboardCell(
            value,
            value,
            state.headers[columnIndex],
          ),
          null,
          draft,
          label,
          value,
        );
      };
      if (isStatus || isImplementationDate) {
        editor.addEventListener("change", commitDraft);
      }
      editor.addEventListener("blur", commitDraft);
    }
    td.replaceChildren(isStatus
      ? addDropdownOptionEditor(
        editor,
        "statusremarks",
        state.headers[columnIndex],
      )
      : isImplementationDate
      ? editor.parentElement
      : editor);
    if (isImplementationDate) {
      editor.parentElement?.querySelector(".date-picker-display")?.focus();
    } else {
      editor.focus();
    }
  });
  td.replaceChildren(display);
}

function createMomDraftRow() {
  return { values: Array(state.headers.length).fill("") };
}

function updateMomSaveButton() {
  if (!els.momSaveRowsButton) return;
  const hasValues = state.momDraftRows.some((draft) =>
    draft.values.some((value) => String(value ?? "").trim())
  );
  els.momSaveRowsButton.disabled = state.savingMomRows ||
    state.savingMomCells > 0 || !hasValues ||
    !getMomEditableColumnIndexes();
}

function addMomDraftRow() {
  if (
    dashboardKey(state.activeDashboard) !== "dashboard 1" ||
    !getMomEditableColumnIndexes() ||
    state.savingMomRows ||
    state.savingMomCells > 0 ||
    state.momDraftRows.length >= 100
  ) return;
  state.momDraftRows.push(createMomDraftRow());
  renderTable();
}

function renderMomCurrentMeeting(rows) {
  const isMom = dashboardKey(state.activeDashboard) === "dashboard 1";
  const indexes = isMom ? getMomEditableColumnIndexes() : null;
  els.momCurrentMeetingSection.classList.toggle("hidden", !isMom || !indexes);
  els.momCurrentMeetingHead.replaceChildren();
  els.momCurrentMeetingBody.replaceChildren();
  if (!indexes) {
    updateMomSaveButton();
    return;
  }

  const header = document.createElement("tr");
  MOM_EDITABLE_HEADERS.forEach((label) => {
    const th = document.createElement("th");
    th.textContent = label;
    header.appendChild(th);
  });
  els.momCurrentMeetingHead.appendChild(header);

  const meetingRows = [
    ...rows.flatMap((row) => {
      const rowIndex = getStateRowIndex(row);
      return rowIndex < 0 ? [] : [{ row, rowIndex }];
    }),
    ...state.momDraftRows.map((draft) => ({ draft })),
  ];
  meetingRows.forEach((meetingRow, meetingIndex) => {
    const tr = document.createElement("tr");
    const savedRowIndex = Number.isInteger(meetingRow.rowIndex)
      ? meetingRow.rowIndex
      : null;
    const row = savedRowIndex === null
      ? null
      : state.rows[savedRowIndex];
    const draft = meetingRow.draft || null;
    tr.className = savedRowIndex === null ? "mom-draft-row" : "mom-saved-row";
    indexes.forEach((columnIndex) => {
      if (columnIndex === indexes[0] && meetingIndex > 0) return;
      const value = savedRowIndex === null
        ? String(draft.values[columnIndex] ?? "")
        : String(row[columnIndex] ?? "");
      const rawRow = savedRowIndex === null
        ? null
        : state.rawRows[state.rowNumbers[savedRowIndex] - 1] || null;
      const td = document.createElement("td");
      if (columnIndex === indexes[0] && meetingIndex === 0) {
        td.rowSpan = meetingRows.length;
      }
      showMomCellDisplay(
        td,
        columnIndex,
        formatDashboardCell(
          value,
          rawRow?.[columnIndex] ?? value,
          state.headers[columnIndex],
        ),
        savedRowIndex,
        draft,
        undefined,
        value,
      );
      tr.appendChild(td);
    });
    els.momCurrentMeetingBody.appendChild(tr);
  });
  updateMomSaveButton();
}

async function saveMomCell(editor, rowIndex, columnIndex) {
  const value = normalizeHeader(state.headers[columnIndex]) ===
      "dateofimplementation"
    ? editor.value
    : editor.value.toUpperCase();
  editor.value = value;
  const previousValue = editor.dataset.savedValue ?? "";
  if (value === previousValue) {
    const cell = editor.closest("td");
    if (cell) {
      const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
      showMomCellDisplay(
        cell,
        columnIndex,
        formatDashboardCell(value, rawRow[columnIndex], state.headers[columnIndex]),
        rowIndex,
        null,
        undefined,
        value,
      );
    }
    return;
  }
  const rowNumber = state.rowNumbers[rowIndex];
  if (!Number.isInteger(rowNumber)) {
    editor.value = previousValue;
    syncFormattedDatePicker(editor);
    toast("Could not identify this M.O.M row. Refresh the table and try again.");
    return;
  }

  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const cell = editor.closest("td");
  state.savingMomCells += 1;
  editor.disabled = true;
  updateCrudControls();
  updateRefreshButton();
  if (cell) cell.dataset.saveState = "saving";
  try {
    await api("momCellUpdate", {
      sheetName,
      rowNumber,
      columnIndex,
      value,
    });
    if (
      state.spreadsheetId === spreadsheetId &&
      state.sheetName === sheetName &&
      state.rowNumbers[rowIndex] === rowNumber
    ) {
      state.rows[rowIndex][columnIndex] = value;
      const rawRow = state.rawRows[rowNumber - 1];
      if (rawRow) rawRow[columnIndex] = value;
      editor.dataset.savedValue = value;
      if (columnIndex === getMomDateColumnIndex()) {
        updateMomWeekOptions();
        renderTable();
      } else if (cell) {
        cell.removeAttribute("data-save-state");
        const updatedRawRow = state.rawRows[rowNumber - 1] || [];
        showMomCellDisplay(
          cell,
          columnIndex,
          formatDashboardCell(value, updatedRawRow[columnIndex], state.headers[columnIndex]),
          rowIndex,
          null,
          undefined,
          value,
        );
      }
      if (dashboardKey(state.activeDashboard) === "dashboard 1") {
        updateMomSummary(filteredRows());
      }
    }
  } catch (error) {
    editor.value = previousValue;
    syncFormattedDatePicker(editor);
    if (cell) cell.dataset.saveState = "error";
    toast(error.message || "Could not save this M.O.M cell.");
  } finally {
    editor.disabled = false;
    state.savingMomCells = Math.max(0, state.savingMomCells - 1);
    updateCrudControls();
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

async function saveMomDraftRows() {
  const indexes = getMomEditableColumnIndexes();
  if (
    dashboardKey(state.activeDashboard) !== "dashboard 1" ||
    !indexes ||
    state.savingMomRows ||
    state.savingMomCells > 0
  ) return;
  const drafts = state.momDraftRows.filter((draft) =>
    draft.values.some((value) => String(value ?? "").trim())
  );
  if (!drafts.length) return;
  const rows = drafts.map((draft) => ({
    dateWeek: String(draft.values[indexes[0]] ?? "").toUpperCase(),
    concern: String(draft.values[indexes[1]] ?? "").toUpperCase(),
    action: String(draft.values[indexes[2]] ?? "").toUpperCase(),
    responsible: String(draft.values[indexes[3]] ?? "").toUpperCase(),
    dateOfImplementation: String(draft.values[indexes[4]] ?? "").toUpperCase(),
    statusRemarks: String(draft.values[indexes[5]] ?? "").toUpperCase(),
  }));
  const currentMeetingHasRows = state.momCurrentMeetingStartRowNumber &&
    state.rowNumbers.some((rowNumber) =>
      rowNumber > state.momCurrentMeetingStartRowNumber
    );
  if (
    (!state.momCurrentMeetingStartRowNumber || !currentMeetingHasRows) &&
    !rows[0].dateWeek.trim()
  ) {
    toast("Enter the DATE/WEEK value in the first row before saving.");
    return;
  }
  const allowedMomStatuses = getDashboardDropdownOptionValues(
    "statusremarks",
    MOM_STATUS_OPTIONS,
  );
  if (
    rows.some(({ statusRemarks }) =>
      statusRemarks && !allowedMomStatuses.includes(statusRemarks.toUpperCase())
    )
  ) {
    toast("Choose Pending, Ongoing, or Done for STATUS REMARKS.");
    return;
  }

  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  state.savingMomRows = true;
  updateCrudControls();
  updateRefreshButton();
  renderMomCurrentMeeting(
    state.momCurrentMeetingStartRowNumber
      ? state.rows.filter((row, index) =>
        state.rowNumbers[index] > state.momCurrentMeetingStartRowNumber
      )
      : [],
  );
  try {
    await api("momAppend", { sheetName, rows });
    if (state.spreadsheetId === spreadsheetId && state.sheetName === sheetName) {
      state.momDraftRows = [createMomDraftRow()];
      const refreshed = await loadSheetData();
      toast(refreshed
        ? "Current meeting rows saved."
        : "Current meeting rows were saved, but the table could not refresh. Use Refresh to reload them.");
    } else {
      toast("Current meeting rows saved.");
    }
  } catch (error) {
    toast(error.message || "Could not save the current meeting rows.");
  } finally {
    state.savingMomRows = false;
    updateCrudControls();
    updateRefreshButton();
    applyPendingAppUpdate();
    if (state.spreadsheetId === spreadsheetId && state.sheetName === sheetName) {
      renderTable();
    }
  }
}

function renderIdrSummary(rows) {
  const columns = IDR_SUMMARY_COLUMNS.map((column) => ({
    ...column,
    index: column.derived
      ? -1
      : column.aliases
        .map((alias) =>
          state.headers.findIndex((header) =>
            normalizeHeader(header) === normalizeHeader(alias)
          )
        )
        .find((index) => index >= 0) ?? -1,
  }));
  const offenseDateIndex = columns.find(({ key }) =>
    key === "offenseDate"
  )?.index ?? -1;
  const missingHeaders = columns
    .filter((column) => !column.derived && column.index < 0)
    .map((column) => column.label);
  const notices = [];
  if (missingHeaders.length) {
    notices.push(
      `Could not find these IDR columns: ${missingHeaders.join(", ")}.`,
    );
  }
  if (!rows.length) notices.push("No IDR entries match the current search.");
  els.idrSummaryNotice.textContent = notices.join(" ");
  els.idrSummaryNotice.classList.toggle("hidden", !notices.length);

  const headerRow = document.createElement("tr");
  columns.forEach(({ label }) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headerRow.appendChild(cell);
  });
  els.idrSummaryHead.replaceChildren(headerRow);
  if (!rows.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = columns.length;
    cell.textContent = "No matching IDR records.";
    row.appendChild(cell);
    els.idrSummaryBody.replaceChildren(row);
    return;
  }

  const body = document.createDocumentFragment();
  rows.forEach((sourceRow) => {
    const row = document.createElement("tr");
    columns.forEach((column) => {
      const cell = document.createElement("td");
      if (column.key === "aging") {
        cell.textContent = offenseDateIndex < 0
          ? "N/A"
          : getIdrAgingValue(sourceRow[offenseDateIndex]);
      } else if (column.index >= 0) {
        const value = sourceRow[column.index];
        if (column.key === "offenseDate") {
          const date = parseDashboardDate(value, value);
          cell.textContent = date ? formatDashboardDate(date) : String(value ?? "");
        } else {
          cell.textContent = String(value ?? "");
        }
      }
      row.appendChild(cell);
    });
    body.appendChild(row);
  });
  els.idrSummaryBody.replaceChildren(body);
}

function getIdrAgingValue(rawDate) {
  const offenseDate = parseDashboardDate(rawDate, rawDate);
  if (!offenseDate) return "N/A";
  const today = new Date();
  const todaySerial = Date.UTC(
    today.getFullYear(),
    today.getMonth(),
    today.getDate(),
  );
  const offenseDateSerial = Date.UTC(
    offenseDate.getUTCFullYear(),
    offenseDate.getUTCMonth(),
    offenseDate.getUTCDate(),
  );
  const days = Math.max(
    0,
    Math.floor((todaySerial - offenseDateSerial) / 86_400_000),
  );
  return `${days} days`;
}

function renderIdrDashboardSummaries() {
  const areaIndex = getIdrSummaryColumnIndex([
    "AREA",
    "AREA ASSIGNMENT",
    "AREA ASSIGNMENT/SECTION",
    "SECTION",
    "SECTION-BLDG",
    "SECTION/BLDG",
  ]);
  const caseIndex = getIdrSummaryColumnIndex(["INFRACTIONS"]);
  const remarksIndex = getIdrSummaryColumnIndex(["REMARKS"]);
  const missingHeaders = [
    ["AREA", areaIndex],
    ["INFRACTIONS", caseIndex],
    ["REMARKS", remarksIndex],
  ].filter(([, index]) => index < 0).map(([label]) => label);
  els.idrDashboardSummaryNotice.textContent = missingHeaders.length
    ? `Could not build IDR summaries because these columns are missing: ${missingHeaders.join(", ")}.`
    : "";
  els.idrDashboardSummaryNotice.classList.toggle(
    "hidden",
    !missingHeaders.length,
  );

  const areaGroups = new Map();
  state.rows.forEach((sourceRow) => {
    const area = getIdrSummaryGroup(
      areaIndex < 0 ? "" : sourceRow[areaIndex],
      "UNSPECIFIED",
    );
    let group = areaGroups.get(area.key);
    if (!group) {
      group = createIdrSummaryAggregate(area.label, area.key);
      areaGroups.set(area.key, group);
    }
    incrementIdrSummaryAggregate(
      group,
      remarksIndex < 0 ? "" : sourceRow[remarksIndex],
    );
  });

  const previousArea = els.idrSummaryAreaFilter.value;
  const allAreasOption = document.createElement("option");
  allAreasOption.value = "__ALL_AREAS__";
  allAreasOption.textContent = "ALL";
  els.idrSummaryAreaFilter.replaceChildren(allAreasOption);
  areaGroups.forEach((group) => {
    const option = document.createElement("option");
    option.value = group.key;
    option.textContent = group.label;
    els.idrSummaryAreaFilter.appendChild(option);
  });
  const selectedArea = areaGroups.has(previousArea)
    ? previousArea
    : "__ALL_AREAS__";
  els.idrSummaryAreaFilter.value = selectedArea;

  const caseGroups = new Map();
  state.rows.forEach((sourceRow) => {
    const area = getIdrSummaryGroup(
      areaIndex < 0 ? "" : sourceRow[areaIndex],
      "UNSPECIFIED",
    );
    if (selectedArea !== "__ALL_AREAS__" && area.key !== selectedArea) return;

    const caseValue = getIdrSummaryGroup(
      caseIndex < 0 ? "" : sourceRow[caseIndex],
      "UNSPECIFIED",
    );
    let group = caseGroups.get(caseValue.key);
    if (!group) {
      group = createIdrSummaryAggregate(caseValue.label, caseValue.key);
      caseGroups.set(caseValue.key, group);
    }
    incrementIdrSummaryAggregate(
      group,
      remarksIndex < 0 ? "" : sourceRow[remarksIndex],
    );
  });

  const caseOrder = new Map(
    IDR_DROPDOWN_OPTIONS.infractions.map((value, index) => [
      normalizeIdrSummaryText(value),
      index,
    ]),
  );
  const sortedCaseGroups = [...caseGroups.values()].sort((first, second) => {
    const firstOrder = caseOrder.get(first.key);
    const secondOrder = caseOrder.get(second.key);
    if (firstOrder !== undefined || secondOrder !== undefined) {
      if (firstOrder === undefined) return 1;
      if (secondOrder === undefined) return -1;
      return firstOrder - secondOrder;
    }
    return first.label.localeCompare(second.label, undefined, {
      sensitivity: "base",
    });
  });
  renderIdrSummaryAggregateTable(
    els.idrCaseSummaryTable,
    els.idrCaseSummaryBody,
    sortedCaseGroups,
    "No case records for this area.",
  );
  renderIdrSummaryAggregateTable(
    els.idrAreaSummaryTable,
    els.idrAreaSummaryBody,
    [...areaGroups.values()],
    "No IDR area records.",
  );
}

function getIdrSummaryColumnIndex(aliases) {
  return aliases
    .map((alias) =>
      state.headers.findIndex((header) =>
        normalizeHeader(header) === normalizeHeader(alias)
      )
    )
    .find((index) => index >= 0) ?? -1;
}

function normalizeIdrSummaryText(value) {
  return String(value ?? "").trim().replace(/\s+/g, " ").toUpperCase();
}

function getIdrSummaryGroup(value, blankLabel) {
  const label = String(value ?? "").trim().replace(/\s+/g, " ") || blankLabel;
  return { key: normalizeIdrSummaryText(label), label };
}

function createIdrSummaryAggregate(label, key) {
  return {
    label,
    key,
    counts: new Map(IDR_SUMMARY_STATUS_COLUMNS.map(({ key: statusKey }) => [
      statusKey,
      0,
    ])),
    overall: 0,
  };
}

function incrementIdrSummaryAggregate(group, remarks) {
  group.overall += 1;
  const statusKey = normalizeHeader(remarks);
  if (group.counts.has(statusKey)) {
    group.counts.set(statusKey, group.counts.get(statusKey) + 1);
  }
}

function renderIdrSummaryAggregateTable(table, bodyElement, groups, emptyMessage) {
  const totals = createIdrSummaryAggregate("", "");
  groups.forEach((group) => {
    totals.overall += group.overall;
    IDR_SUMMARY_STATUS_COLUMNS.forEach(({ key }) => {
      totals.counts.set(
        key,
        totals.counts.get(key) + group.counts.get(key),
      );
    });
  });
  table.querySelectorAll("[data-idr-total]").forEach((cell) => {
    const key = cell.dataset.idrTotal;
    cell.textContent = key === "overall"
      ? String(totals.overall)
      : String(totals.counts.get(key) || 0);
  });

  if (!groups.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = IDR_SUMMARY_STATUS_COLUMNS.length + 2;
    cell.textContent = emptyMessage;
    row.appendChild(cell);
    bodyElement.replaceChildren(row);
    return;
  }

  const body = document.createDocumentFragment();
  groups.forEach((group) => {
    const row = document.createElement("tr");
    const label = document.createElement("td");
    label.textContent = group.label;
    row.appendChild(label);
    IDR_SUMMARY_STATUS_COLUMNS.forEach(({ key }) => {
      const cell = document.createElement("td");
      const count = group.counts.get(key);
      cell.textContent = count ? String(count) : "";
      row.appendChild(cell);
    });
    const overall = document.createElement("td");
    overall.textContent = String(group.overall);
    row.appendChild(overall);
    body.appendChild(row);
  });
  bodyElement.replaceChildren(body);
}

function renderSummaryReport(rows) {
  els.summaryReportHead.replaceChildren();
  els.summaryReportBody.replaceChildren();
  els.summaryReportLegend.replaceChildren();

  let notice = state.reportsClientRequiredNotice;
  const setNotice = () => {
    els.summaryReportNotice.textContent = notice;
    els.summaryReportNotice.classList.toggle("hidden", !notice);
  };
  const areaIndex = getAreaAssignmentColumnIndex();
  const shiftIndex = findMemberReportColumnIndex(state.headers, ["SHIFT"]);
  REPORT_STATUS_LEGEND.forEach(({ label, code }) => {
    const item = document.createElement("div");
    item.className = "summary-report-legend-item";
    const description = document.createElement("span");
    description.textContent = label;
    const abbreviation = document.createElement("strong");
    abbreviation.textContent = code;
    item.append(description, abbreviation);
    els.summaryReportLegend.appendChild(item);
  });

  const shiftNames = new Set(ATTENDANCE_SHIFT_OPTIONS);
  state.rows.forEach((row) => {
    const shift = String(row[shiftIndex] ?? "").trim().toUpperCase() ||
      "UNASSIGNED";
    shiftNames.add(shift);
  });
  const shifts = [...shiftNames].sort((first, second) => {
    const rank = (shift) => {
      const standardRank = ATTENDANCE_SHIFT_OPTIONS.indexOf(shift);
      return standardRank >= 0 ? standardRank : ATTENDANCE_SHIFT_OPTIONS.length;
    };
    return rank(first) - rank(second) || first.localeCompare(second);
  });
  const columnCount = shifts.length + REPORT_STATUS_LEGEND.length + 3;
  const firstHeaderRow = document.createElement("tr");
  const addHeaderCell = (row, label, options = {}) => {
    const cell = document.createElement("th");
    cell.textContent = label;
    if (options.colSpan) cell.colSpan = options.colSpan;
    if (options.rowSpan) cell.rowSpan = options.rowSpan;
    if (options.title) cell.title = options.title;
    row.appendChild(cell);
  };
  addHeaderCell(firstHeaderRow, "AREA ASSIGNMENT/SECTION", { rowSpan: 2 });
  addHeaderCell(firstHeaderRow, "CLIENT REQUIRED", {
    rowSpan: 2,
    title: 'Client requirement loaded from the "SUMMARY" tab',
  });
  addHeaderCell(firstHeaderRow, "TOTAL PER SHIFT", {
    colSpan: shifts.length,
    title: "Total attendance status entries for each shift in the selected date range",
  });
  addHeaderCell(firstHeaderRow, "STATUS COUNTS", {
    colSpan: REPORT_STATUS_LEGEND.length,
  });
  addHeaderCell(firstHeaderRow, "GRAND TOTAL", { rowSpan: 2 });
  els.summaryReportHead.appendChild(firstHeaderRow);

  const secondHeaderRow = document.createElement("tr");
  shifts.forEach((shift) => addHeaderCell(secondHeaderRow, shift));
  REPORT_STATUS_LEGEND.forEach(({ label, code }) =>
    addHeaderCell(secondHeaderRow, code, { title: label })
  );
  els.summaryReportHead.appendChild(secondHeaderRow);

  if (areaIndex < 0 || shiftIndex < 0) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = columnCount;
    cell.textContent = areaIndex < 0
      ? "AREA ASSIGNMENT/SECTION column not found."
      : "SHIFT column not found.";
    row.appendChild(cell);
    els.summaryReportBody.appendChild(row);
    setNotice();
    return;
  }

  const dateColumns = getSelectedReportsDateColumns();
  const groups = new Map();
  const shiftTotals = new Map(shifts.map((shift) => [shift, 0]));
  const statusByValue = new Map(REPORT_STATUS_LEGEND.map(({ code }) => [
    code.replace(/\s+/g, " ").toUpperCase(),
    code,
  ]));
  const grandTotals = new Map(
    REPORT_STATUS_LEGEND.map(({ code }) => [code, 0]),
  );
  rows.forEach((row) => {
    const area = String(row[areaIndex] ?? "").trim() || "Unassigned";
    const shift = String(row[shiftIndex] ?? "").trim().toUpperCase() || "Unassigned";
    const groupKey = normalizeAreaAssignment(area);
    let group = groups.get(groupKey);
    if (!group) {
      group = {
        area,
        shiftTotals: new Map(shifts.map((name) => [name, 0])),
        counts: new Map(REPORT_STATUS_LEGEND.map(({ code }) => [code, 0])),
      };
      groups.set(groupKey, group);
    }
    dateColumns.forEach(({ index }) => {
      const value = String(row[index] ?? "").trim().replace(/\s+/g, " ").toUpperCase();
      const code = statusByValue.get(value);
      if (!code) return;
      group.counts.set(code, group.counts.get(code) + 1);
      grandTotals.set(code, grandTotals.get(code) + 1);
      if (group.shiftTotals.has(shift)) {
        group.shiftTotals.set(shift, group.shiftTotals.get(shift) + 1);
        shiftTotals.set(shift, shiftTotals.get(shift) + 1);
      }
    });
  });

  const sortedGroups = [...groups.values()].sort((first, second) => {
    return first.area.localeCompare(
      second.area,
      undefined,
      { sensitivity: "base" },
    );
  });
  const appendSummaryRow = (values, className = "") => {
    const row = document.createElement("tr");
    if (className) row.className = className;
    values.forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = String(value);
      row.appendChild(cell);
    });
    els.summaryReportBody.appendChild(row);
  };
  let clientRequiredTotal = 0;
  let canShowClientRequiredTotal = sortedGroups.length > 0;
  const missingClientRequiredAreas = [];
  sortedGroups.forEach((group) => {
    const counts = REPORT_STATUS_LEGEND.map(({ code }) => group.counts.get(code));
    const clientRequired = state.reportsClientRequiredByArea.get(
      normalizeAreaAssignment(group.area),
    );
    if (clientRequired === undefined) {
      canShowClientRequiredTotal = false;
      missingClientRequiredAreas.push(group.area);
    } else {
      const numericValue = Number(clientRequired.replace(/,/g, ""));
      if (clientRequired.trim() && Number.isFinite(numericValue)) {
        clientRequiredTotal += numericValue;
      } else {
        canShowClientRequiredTotal = false;
      }
    }
    appendSummaryRow([
      group.area,
      clientRequired ?? "—",
      ...shifts.map((shift) => group.shiftTotals.get(shift)),
      ...counts,
      counts.reduce((total, count) => total + count, 0),
    ]);
  });
  if (!notice && missingClientRequiredAreas.length) {
    const listedAreas = missingClientRequiredAreas.slice(0, 5).join(", ");
    const additionalCount = missingClientRequiredAreas.length - 5;
    notice = `No CLIENT REQUIRED value found on the SUMMARY tab for: ${listedAreas}${
      additionalCount > 0 ? ` and ${additionalCount} more` : ""
    }.`;
  }
  setNotice();

  const totals = REPORT_STATUS_LEGEND.map(({ code }) => grandTotals.get(code));
  appendSummaryRow(
    [
      "GRAND TOTAL",
      canShowClientRequiredTotal ? clientRequiredTotal : "—",
      ...shifts.map((shift) => shiftTotals.get(shift)),
      ...totals,
      totals.reduce((sum, count) => sum + count, 0),
    ],
    "summary-report-grand-total",
  );
}

async function saveAttendanceCell(
  editor,
  empCode,
  columnIndex,
  dateLabel,
  attendanceDate = "",
  attendanceField = "astat",
) {
  const value = ["shift", "astat"].includes(attendanceField)
    ? editor.value.trim().toUpperCase()
    : editor.value.trim().toUpperCase();
  const previousValue = editor.dataset.savedValue ?? "";
  if (value === previousValue) return;

  if (!empCode) {
    editor.value = previousValue;
    toast("This employee has no EMPCODE. The attendance value was not saved.");
    return;
  }

  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const cell = editor.closest("td");
  editor.disabled = true;
  if (cell) cell.dataset.saveState = "saving";
  try {
    const result = await api("attendanceCellUpdate", {
      sheetName,
      empCode,
      columnIndex,
      value,
      attendanceDate,
      field: attendanceField,
    });
    if (
      state.spreadsheetId === spreadsheetId &&
      state.sheetName === sheetName
    ) {
      if (result?.createdDateHeader) {
        const dateStartColumnIndex = Number.isInteger(
            result.dateStartColumnIndex,
          )
          ? result.dateStartColumnIndex
          : columnIndex;
        state.headers[dateStartColumnIndex] = dateLabel;
        const headerRow = state.rawRows[state.headerRowNumber - 1];
        if (headerRow) headerRow[dateStartColumnIndex] = dateLabel;
        const subheaderRow = state.rawRows[state.headerRowNumber];
        if (subheaderRow) {
          getAttendanceDateFields().forEach(({ label, offset }) => {
            subheaderRow[dateStartColumnIndex + offset] = label;
          });
        }
      }
      const empCodeIndex = getAttendanceMasterlistColumns()
        .find((column) => column.label === "EMPCODE")?.index ?? -1;
      const matchingRows = state.rows.filter((row) =>
        String(row[empCodeIndex] ?? "").trim().toUpperCase() ===
          empCode.toUpperCase()
      );
      const matchingIndex = matchingRows.length === 1
        ? getStateRowIndex(matchingRows[0])
        : -1;
      if (
        matchingIndex >= 0 &&
        state.rowNumbers[matchingIndex] === result?.rowNumber
      ) {
        matchingRows[0][columnIndex] = value;
        const rawRow = state.rawRows[result.rowNumber - 1];
        if (rawRow) rawRow[columnIndex] = value;
      } else {
        await loadSheetData();
      }
    }
    editor.dataset.savedValue = value;
    if (cell) cell.dataset.saveState = "saved";
    window.setTimeout(() => {
      if (cell?.dataset.saveState === "saved") delete cell.dataset.saveState;
    }, 1200);
  } catch (error) {
    editor.value = previousValue;
    if (cell) delete cell.dataset.saveState;
    toast(
      error.message ||
    `Could not save ${attendanceField} for ${dateLabel || "this row"}.`,
    );
  } finally {
    editor.disabled = false;
  }
}

function findMemberReportColumnIndex(headers, aliases) {
  const normalizedAliases = new Set(aliases.map(normalizeHeader));
  return headers.findIndex((header) =>
    normalizedAliases.has(normalizeHeader(header))
  );
}

function getMemberReportDate(row, rowIndex, dateColumnIndex) {
  if (dateColumnIndex < 0) return null;
  const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
  return parseDashboardDate(row[dateColumnIndex], rawRow[dateColumnIndex]);
}

function getMemberReportRows(status, dateColumnIndex, monthSelect, yearSelect) {
  const month = Number(monthSelect.value) || 0;
  const year = Number(yearSelect.value) || 0;
  return state.rows.flatMap((row, index) => {
    if (
      String(row[MASTERLIST_STATUS_COLUMN_INDEX] ?? "").trim().toUpperCase() !==
        status
    ) return [];
    if (!month && !year) return [{ row, index }];
    const date = getMemberReportDate(row, index, dateColumnIndex);
    if (!date) return [];
    if (month && date.getUTCMonth() + 1 !== month) return [];
    if (year && date.getUTCFullYear() !== year) return [];
    return [{ row, index }];
  });
}

function updateMemberReportYearOptions(select, status, dateColumnIndex) {
  const previousValue = select.value;
  const years = [...new Set(state.rows.flatMap((row, index) => {
    if (
      String(row[MASTERLIST_STATUS_COLUMN_INDEX] ?? "").trim().toUpperCase() !==
        status
    ) return [];
    const date = getMemberReportDate(row, index, dateColumnIndex);
    return date ? [date.getUTCFullYear()] : [];
  }))].sort((a, b) => a - b);

  select.replaceChildren(new Option("All years", ""));
  years.forEach((year) => select.add(new Option(String(year), String(year))));
  select.value = years.includes(Number(previousValue)) ? previousValue : "";
}

function getMemberReportReasonData() {
  const separatedTable = state.memberReportSeparatedTable;
  const separatedCodeIndex = separatedTable
    ? findMemberReportColumnIndex(separatedTable.headers, [
      "EMPCODE",
      "EMPLOYEE CODE",
      "EMP CODE",
    ])
    : -1;
  const reasonIndex = separatedTable
    ? findMemberReportColumnIndex(separatedTable.headers, [
      "REASON OF SEPARATION",
    ])
    : -1;
  const reasonsByEmployeeCode = new Map();
  if (separatedTable && separatedCodeIndex >= 0 && reasonIndex >= 0) {
    separatedTable.rows.forEach((row) => {
      const employeeCode = String(row[separatedCodeIndex] ?? "")
        .trim()
        .toUpperCase();
      const reason = String(row[reasonIndex] ?? "").trim();
      if (employeeCode && reason && !reasonsByEmployeeCode.has(employeeCode)) {
        reasonsByEmployeeCode.set(employeeCode, reason);
      }
    });
  }
  return {
    separatedCodeIndex,
    reasonIndex,
    reasonsByEmployeeCode,
  };
}

function renderMemberReportRows(tbody, rows, emptyMessage) {
  tbody.replaceChildren();
  if (!rows.length) {
    const tr = document.createElement("tr");
    const td = document.createElement("td");
    td.colSpan = tbody.closest("table").tHead.rows[0].cells.length;
    td.textContent = emptyMessage;
    tr.appendChild(td);
    tbody.appendChild(tr);
    return;
  }

  const fragment = document.createDocumentFragment();
  rows.forEach((values) => {
    const tr = document.createElement("tr");
    values.forEach((value) => {
      const td = document.createElement("td");
      td.textContent = String(value ?? "");
      tr.appendChild(td);
    });
    fragment.appendChild(tr);
  });
  tbody.replaceChildren(fragment);
}

function renderMemberReport() {
  const areaIndex = findMemberReportColumnIndex(state.headers, [
    "AREA",
    "AREA ASSIGNMENT/SECTION",
    "AREA ASSIGNMENT",
    "SECTION",
  ]);
  const hireDateIndex = findMemberReportColumnIndex(state.headers, [
    "DATE HIRED",
    "DATE OF HIRE",
    "HIRING DATE",
  ]);
  const lastDayIndex = findMemberReportColumnIndex(state.headers, [
    "LAST DAY",
  ]);
  const employeeCodeIndex = findMemberReportColumnIndex(state.headers, [
    "EMPCODE",
    "EMPLOYEE CODE",
    "EMP CODE",
  ]);
  const fullNameIndex = findMemberReportColumnIndex(state.headers, [
    "FULL NAME",
    "EMPLOYEE NAME",
    "NAME",
  ]);
  const warnings = state.memberReportNotice ? [state.memberReportNotice] : [];

  if (areaIndex < 0) {
    warnings.push(`The "${state.sheetName}" tab needs an AREA column.`);
    els.activeMemberTotalHC.textContent = "0";
    els.inactiveMemberTotalHC.textContent = "0";
    renderMemberReportRows(
      els.activeMemberReportBody,
      [],
      "AREA column not found.",
    );
    renderMemberReportRows(
      els.inactiveMemberReportBody,
      [],
      "AREA column not found.",
    );
    els.memberReportNotice.textContent = [...new Set(warnings)].join(" ");
    els.memberReportNotice.classList.remove("hidden");
    return;
  }
  if (state.headers.length <= MASTERLIST_STATUS_COLUMN_INDEX) {
    warnings.push(`The status column AQ was not found on "${state.sheetName}".`);
  }
  if (hireDateIndex < 0) warnings.push("The DATE HIRED column is required for the active member filters.");
  if (lastDayIndex < 0) warnings.push("The LAST DAY column is required for the inactive member filters.");

  updateMemberReportYearOptions(
    els.activeMemberYear,
    "ACTIVE",
    hireDateIndex,
  );
  updateMemberReportYearOptions(
    els.inactiveMemberYear,
    "SEPARATED",
    lastDayIndex,
  );

  const activeRows = getMemberReportRows(
    "ACTIVE",
    hireDateIndex,
    els.activeMemberMonth,
    els.activeMemberYear,
  );
  els.activeMemberTotalHC.textContent = String(activeRows.length);
  const activeGroups = new Map();
  activeRows.forEach(({ row }) => {
    const area = String(row[areaIndex] ?? "").trim() || "No area recorded";
    activeGroups.set(area, (activeGroups.get(area) || 0) + 1);
  });
  const activeOutput = [...activeGroups.entries()]
    .sort(([areaA], [areaB]) => areaA.localeCompare(areaB));
  renderMemberReportRows(
    els.activeMemberReportBody,
    activeOutput,
    "No active members match this filter.",
  );

  const separatedTable = state.memberReportSeparatedTable;
  const {
    separatedCodeIndex,
    reasonIndex,
    reasonsByEmployeeCode,
  } = getMemberReportReasonData();
  if (employeeCodeIndex < 0) {
    warnings.push("The EMPCODE column is required to match inactive members with SEPARATED* reasons.");
  }
  if (
    separatedTable &&
    (separatedCodeIndex < 0 || reasonIndex < 0)
  ) {
    warnings.push('The "SEPARATED*" tab needs EMPCODE and REASON OF SEPARATION columns.');
  }

  const inactiveRows = getMemberReportRows(
    "SEPARATED",
    lastDayIndex,
    els.inactiveMemberMonth,
    els.inactiveMemberYear,
  );
  els.inactiveMemberTotalHC.textContent = String(inactiveRows.length);
  let missingReasonCount = 0;
  const missingReasonEmployees = [];
  const inactiveGroups = new Map();
  inactiveRows.forEach(({ row }) => {
    const area = String(row[areaIndex] ?? "").trim() || "No area recorded";
    const employeeCode = String(row[employeeCodeIndex] ?? "").trim().toUpperCase();
    const reason = reasonsByEmployeeCode.get(employeeCode) || "Reason not found";
    if (reason === "Reason not found") {
      missingReasonCount += 1;
      const fullName = String(row[fullNameIndex] ?? "").trim();
      missingReasonEmployees.push(
        `${employeeCode || "EMPCODE MISSING"} (${fullName || "FULL NAME MISSING"})`,
      );
    }
    const key = JSON.stringify([area, reason]);
    const group = inactiveGroups.get(key);
    if (group) group.count += 1;
    else inactiveGroups.set(key, { area, reason, count: 1 });
  });
  if (missingReasonCount) {
    warnings.push(
      `${missingReasonCount} inactive member(s) have no matching reason in SEPARATED*: ${missingReasonEmployees.join("; ")}.`,
    );
  }
  const inactiveOutput = [...inactiveGroups.values()]
    .sort((groupA, groupB) =>
      groupA.area.localeCompare(groupB.area) ||
      groupA.reason.localeCompare(groupB.reason)
    )
    .map(({ area, reason, count }) => [area, count, reason]);
  renderMemberReportRows(
    els.inactiveMemberReportBody,
    inactiveOutput,
    "No inactive members match this filter.",
  );

  els.memberReportNotice.textContent = [...new Set(warnings)].join(" ");
  els.memberReportNotice.classList.toggle("hidden", warnings.length === 0);
}

function renderMasterlistAttrition() {
  const lastDayIndex = findMemberReportColumnIndex(state.headers, ["LAST DAY"]);
  const employeeCodeIndex = findMemberReportColumnIndex(state.headers, [
    "EMPCODE",
    "EMPLOYEE CODE",
    "EMP CODE",
  ]);
  const fullNameIndex = findMemberReportColumnIndex(state.headers, [
    "FULL NAME",
    "EMPLOYEE NAME",
    "NAME",
  ]);
  const areaIndex = findMemberReportColumnIndex(state.headers, [
    "AREA",
    "AREA ASSIGNMENT/SECTION",
    "AREA ASSIGNMENT",
    "SECTION",
  ]);
  const positionIndex = findMemberReportColumnIndex(state.headers, ["POSITION"]);
  const warnings = state.memberReportNotice ? [state.memberReportNotice] : [];
  if (lastDayIndex < 0) {
    warnings.push("The LAST DAY column is required for the attrition date filters.");
  }
  if (employeeCodeIndex < 0) {
    warnings.push("The EMPCODE column is required to match separation reasons.");
  }
  if (state.headers.length <= MASTERLIST_STATUS_COLUMN_INDEX) {
    warnings.push(`The status column AQ was not found on "${state.sheetName}".`);
  }

  const {
    separatedCodeIndex,
    reasonIndex,
    reasonsByEmployeeCode,
  } = getMemberReportReasonData();
  const separatedTable = state.memberReportSeparatedTable;
  if (
    separatedTable &&
    (separatedCodeIndex < 0 || reasonIndex < 0)
  ) {
    warnings.push('The "SEPARATED*" tab needs EMPCODE and REASON OF SEPARATION columns.');
  }

  updateMemberReportYearOptions(
    els.masterlistAttritionYear,
    "SEPARATED",
    lastDayIndex,
  );
  const fromDate = parseDashboardDate(els.masterlistAttritionFromDate.value);
  const toDate = parseDashboardDate(els.masterlistAttritionToDate.value);
  const invalidDateRange = fromDate && toDate && fromDate > toDate;
  if (invalidDateRange) {
    warnings.push("The From date must be on or before the To date.");
  }

  const monthOrYearSelected =
    Boolean(els.masterlistAttritionMonth.value) ||
    Boolean(els.masterlistAttritionYear.value);
  const dateFilteredRows = invalidDateRange
    ? []
    : getMemberReportRows(
      "SEPARATED",
      lastDayIndex,
      els.masterlistAttritionMonth,
      els.masterlistAttritionYear,
    ).filter(({ row, index }) => {
      const date = getMemberReportDate(row, index, lastDayIndex);
      if ((fromDate || toDate || monthOrYearSelected) && !date) return false;
      if (fromDate && date < fromDate) return false;
      if (toDate && date > toDate) return false;
      return true;
    });

  const reasonValues = new Set();
  let hasMissingReason = false;
  dateFilteredRows.forEach(({ row }) => {
    const employeeCode = employeeCodeIndex >= 0
      ? String(row[employeeCodeIndex] ?? "").trim().toUpperCase()
      : "";
    const reason = reasonsByEmployeeCode.get(employeeCode);
    if (reason) reasonValues.add(reason);
    else hasMissingReason = true;
  });
  const previousReason = els.masterlistAttritionReason.value;
  const reasonOptions = [
    new Option("All reasons", ""),
    ...[...reasonValues]
      .sort((a, b) => a.localeCompare(b))
      .map((reason) => new Option(reason, reason)),
  ];
  if (hasMissingReason) {
    reasonOptions.push(new Option("Reason not found", "Reason not found"));
  }
  els.masterlistAttritionReason.replaceChildren(...reasonOptions);
  els.masterlistAttritionReason.value = reasonOptions.some((option) =>
      option.value === previousReason
    )
    ? previousReason
    : "";
  const selectedReason = els.masterlistAttritionReason.value;
  const filteredRows = dateFilteredRows.filter(({ row }) => {
    const employeeCode = employeeCodeIndex >= 0
      ? String(row[employeeCodeIndex] ?? "").trim().toUpperCase()
      : "";
    const reason = reasonsByEmployeeCode.get(employeeCode) || "Reason not found";
    return !selectedReason || reason === selectedReason;
  });

  const missingReasonCount = filteredRows.filter(({ row }) => {
    const employeeCode = employeeCodeIndex >= 0
      ? String(row[employeeCodeIndex] ?? "").trim().toUpperCase()
      : "";
    return !reasonsByEmployeeCode.get(employeeCode);
  }).length;
  if (missingReasonCount) {
    warnings.push(
      `${missingReasonCount} separated employee(s) have no matching REASON OF SEPARATION.`,
    );
  }

  els.masterlistAttritionTotal.textContent = String(filteredRows.length);
  renderMemberReportRows(
    els.masterlistAttritionBody,
    filteredRows.map(({ row, index }) => {
      const rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const employeeCode = employeeCodeIndex >= 0
        ? String(row[employeeCodeIndex] ?? "").trim()
        : "";
      const reason = reasonsByEmployeeCode.get(employeeCode.toUpperCase()) ||
        "Reason not found";
      return [
        employeeCode,
        fullNameIndex >= 0 ? row[fullNameIndex] : "",
        areaIndex >= 0 ? row[areaIndex] : "",
        positionIndex >= 0 ? row[positionIndex] : "",
        lastDayIndex >= 0
          ? formatDashboardDateLabel(row[lastDayIndex], rawRow[lastDayIndex])
          : "",
        reason,
      ];
    }),
    "No separated employees match these filters.",
  );
  els.masterlistAttritionNotice.textContent = [...new Set(warnings)].join(" ");
  els.masterlistAttritionNotice.classList.toggle("hidden", warnings.length === 0);
}

function loadMikaXlsx() {
  if (
    globalThis.XLSX && globalThis.XLSX.read && globalThis.XLSX.utils
  ) {
    return Promise.resolve(globalThis.XLSX);
  }
  if (!mikaXlsxLibraryPromise) {
    mikaXlsxLibraryPromise = new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = MIKA_XLSX_CDN_URL;
      script.integrity = MIKA_XLSX_INTEGRITY;
      script.crossOrigin = "anonymous";
      script.onload = () => {
        if (
          !globalThis.XLSX || !globalThis.XLSX.read ||
          !globalThis.XLSX.utils
        ) {
          script.remove();
          reject(new Error("The Excel reader did not initialize. Reload and try again."));
          return;
        }
        resolve(globalThis.XLSX);
      };
      script.onerror = () => {
        script.remove();
        reject(
          new Error("Could not load the Excel reader. Check your internet connection and try again."),
        );
      };
      document.head.append(script);
    }).catch((error) => {
      mikaXlsxLibraryPromise = null;
      throw error;
    });
  }
  return mikaXlsxLibraryPromise;
}

function openMikaUploadDialog() {
  if (!isMasterlistTemplateSheet() || !state.headers.length) return;
  state.mikaUploadReadToken += 1;
  state.readingMikaUpload = false;
  state.mikaUploadRows = null;
  els.mikaUploadForm.reset();
  els.mikaUploadFileName.textContent = "No file selected.";
  els.mikaUploadRowCount.textContent = "";
  els.mikaUploadRowCount.classList.add("hidden");
  els.mikaUploadMessage.textContent = "";
  els.mikaUploadMessage.classList.remove("error", "success");
  els.mikaUploadMessage.classList.add("hidden");
  els.submitMikaUploadButton.disabled = true;
  els.mikaUploadDialog.showModal();
}

function closeMikaUploadDialog() {
  if (state.savingMikaUpload) return;
  if (els.mikaUploadDialog.open) els.mikaUploadDialog.close();
}

function validateMikaUploadRows(rows) {
  const expectedHeaders = [
    "Employee No.",
    "Full Name",
    "Client",
    "Position",
    "Work Status",
    "Work Type",
  ];
  const expectedNormalizedHeaders = expectedHeaders.map(normalizeHeader);
  const normalizedRows = rows
    .map((row) => row.map((cell) => String(cell ?? "").trim()))
    .map((row) => {
      while (row.length && !row[row.length - 1]) row.pop();
      return row;
    })
    .filter((row) => row.some(Boolean));
  if (!normalizedRows.length) {
    throw new Error("The workbook does not contain any employee rows.");
  }

  const firstRowHeaders = normalizedRows[0].map(normalizeHeader);
  if (firstRowHeaders[0] === expectedNormalizedHeaders[0]) {
    if (
      firstRowHeaders.length !== expectedNormalizedHeaders.length ||
      firstRowHeaders.some((header, index) =>
        header !== expectedNormalizedHeaders[index]
      )
    ) {
      throw new Error(
        "The header row must be Employee No., Full Name, Client, Position, Work Status, Work Type.",
      );
    }
    normalizedRows.shift();
  }
  if (!normalizedRows.length) {
    throw new Error("The workbook does not contain any employee rows.");
  }
  if (normalizedRows.length > 5000) {
    throw new Error("Upload no more than 5,000 employee rows at a time.");
  }

  const seenEmployeeCodes = new Set();
  let totalCharacters = 0;
  return normalizedRows.map((row, index) => {
    if (row.length !== expectedHeaders.length) {
      throw new Error(`Row ${index + 1} must contain exactly six columns.`);
    }
    if (!row[0]) {
      throw new Error(`Row ${index + 1} is missing the Employee No.`);
    }
    if (!row[1]) {
      throw new Error(`Row ${index + 1} is missing the Full Name.`);
    }
    for (const cell of row) {
      if (cell.length > 1000) {
        throw new Error(
          `Row ${index + 1} contains a cell longer than 1,000 characters.`,
        );
      }
      totalCharacters += cell.length;
      if (totalCharacters > 2_000_000) {
        throw new Error("The workbook data is too large to upload.");
      }
    }
    const employeeCode = row[0].toUpperCase();
    if (seenEmployeeCodes.has(employeeCode)) {
      throw new Error(`Employee No. "${row[0]}" appears more than once.`);
    }
    seenEmployeeCodes.add(employeeCode);
    return row;
  });
}

function parseMikaUploadWorkbook(XLSX, workbook) {
  const expectedHeaders = [
    "Employee No.",
    "Full Name",
    "Client",
    "Position",
    "Work Status",
    "Work Type",
  ].map(normalizeHeader);
  const worksheets = workbook.SheetNames.map((name) => {
    const worksheet = workbook.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      raw: false,
      defval: "",
      blankrows: false,
    }).map((row) => row.map((cell) => String(cell ?? "").trim()));
    return {
      name,
      rows: rows.map((row) => {
        while (row.length && !row[row.length - 1]) row.pop();
        return row;
      }).filter((row) => row.some(Boolean)),
    };
  }).filter((sheet) => sheet.rows.length);
  if (!worksheets.length) {
    throw new Error("The workbook has no non-empty worksheets.");
  }

  const headerMatches = [];
  let malformedHeaderFound = false;
  for (const worksheet of worksheets) {
    worksheet.rows.forEach((row, rowIndex) => {
      const headers = row.map(normalizeHeader);
      if (headers[0] !== expectedHeaders[0]) return;
      if (
        headers.length === expectedHeaders.length &&
        headers.every((header, index) => header === expectedHeaders[index])
      ) {
        headerMatches.push({ worksheet, rowIndex });
      } else {
        malformedHeaderFound = true;
      }
    });
  }

  let rows;
  if (headerMatches.length > 1) {
    throw new Error("The workbook has more than one sheet with the MIKA headers.");
  }
  if (headerMatches.length === 1) {
    const match = headerMatches[0];
    rows = match.worksheet.rows.slice(match.rowIndex + 1);
  } else if (malformedHeaderFound) {
    throw new Error(
      "The header row must be Employee No., Full Name, Client, Position, Work Status, Work Type.",
    );
  } else if (worksheets.length === 1) {
    rows = worksheets[0].rows;
  } else {
    throw new Error(
      "Include the six column headers so the correct worksheet can be identified, or use a workbook with one non-empty sheet.",
    );
  }
  return validateMikaUploadRows(rows);
}

async function parseMikaUploadFile(file) {
  const XLSX = await loadMikaXlsx();
  const workbook = XLSX.read(await file.arrayBuffer(), {
    type: "array",
    sheetRows: 5005,
  });
  return parseMikaUploadWorkbook(XLSX, workbook);
}

async function updateMikaUploadPreview() {
  const readToken = ++state.mikaUploadReadToken;
  const file = els.mikaUploadFile.files[0];
  state.mikaUploadRows = null;
  els.mikaUploadFileName.textContent = file
    ? file.name
    : "No file selected.";
  els.mikaUploadRowCount.textContent = "";
  els.mikaUploadRowCount.classList.add("hidden");
  els.mikaUploadMessage.textContent = "";
  els.mikaUploadMessage.classList.remove("error", "success");
  els.mikaUploadMessage.classList.add("hidden");
  els.submitMikaUploadButton.disabled = true;

  if (!file) {
    state.readingMikaUpload = false;
    updateCrudControls();
    return;
  }
  if (!file.name.toLowerCase().endsWith(".xlsx")) {
    els.mikaUploadMessage.textContent = "Choose an Excel workbook with the .xlsx extension.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
    state.readingMikaUpload = false;
    updateCrudControls();
    return;
  }
  if (!file.size || file.size > MAX_MIKA_UPLOAD_FILE_BYTES) {
    els.mikaUploadMessage.textContent = file.size
      ? "The workbook must be 10 MB or smaller."
      : "The selected workbook is empty.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
    state.readingMikaUpload = false;
    updateCrudControls();
    return;
  }

  state.readingMikaUpload = true;
  els.mikaUploadRowCount.textContent = "Reading workbook...";
  els.mikaUploadRowCount.classList.remove("hidden");
  updateCrudControls();
  try {
    const rows = await parseMikaUploadFile(file);
    if (readToken !== state.mikaUploadReadToken) return;
    state.mikaUploadRows = rows;
    els.mikaUploadRowCount.textContent =
      `${rows.length} employee ${rows.length === 1 ? "row" : "rows"} ready to upload.`;
  } catch (error) {
    if (readToken !== state.mikaUploadReadToken) return;
    els.mikaUploadRowCount.textContent = "";
    els.mikaUploadRowCount.classList.add("hidden");
    els.mikaUploadMessage.textContent = error.message ||
      "Could not read the Excel workbook.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
  } finally {
    if (readToken === state.mikaUploadReadToken) {
      state.readingMikaUpload = false;
      els.submitMikaUploadButton.disabled =
        !state.mikaUploadRows || state.savingMikaUpload;
      updateCrudControls();
    }
  }
}

async function saveMikaUpload(event) {
  event.preventDefault();
  if (state.savingMikaUpload || state.readingMikaUpload) return;

  const rows = state.mikaUploadRows;
  const file = els.mikaUploadFile.files[0];
  if (!rows || !file) {
    els.mikaUploadMessage.textContent = "Choose a valid .xlsx workbook first.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
    return;
  }

  const confirmed = await confirmModal(
    `Upload "${file.name}" and replace the existing data in MIKA!A3:F with ${rows.length} employee rows? Rows 1–2 and formatting will be preserved.`,
  );
  if (!confirmed || !els.mikaUploadDialog.open) return;

  state.savingMikaUpload = true;
  els.mikaUploadFile.disabled = true;
  els.closeMikaUploadButton.disabled = true;
  els.cancelMikaUploadButton.disabled = true;
  els.submitMikaUploadButton.disabled = true;
  els.submitMikaUploadButton.textContent = "Uploading...";
  els.mikaUploadMessage.textContent = "Replacing MIKA data...";
  els.mikaUploadMessage.classList.remove("hidden", "error", "success");
  try {
    const result = await api("mikaDataReplace", {
      sheetName: state.sheetName,
      rows,
    });
    els.mikaUploadDialog.close();
    toast(
      `${result.updatedRows} employee ${
        result.updatedRows === 1 ? "row was" : "rows were"
      } uploaded to MIKA.`,
    );
  } catch (error) {
    els.mikaUploadMessage.textContent =
      error.message || "Could not replace the MIKA data.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
  } finally {
    state.savingMikaUpload = false;
    els.mikaUploadFile.disabled = false;
    els.closeMikaUploadButton.disabled = false;
    els.cancelMikaUploadButton.disabled = false;
    els.submitMikaUploadButton.textContent = "Upload and replace";
    if (els.mikaUploadDialog.open) {
      els.submitMikaUploadButton.disabled = !state.mikaUploadRows;
    }
    updateCrudControls();
    applyPendingAppUpdate();
  }
}

async function openRowDialog(rowIndex = null, masterlistMode = "active") {
  const isMasterlist = isMasterlistTemplateSheet();
  const isIdrEntry = isIdrSheet() && rowIndex === null;
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  const isPlantillaCrossTraining = isManningCrossTrainingSheet();
  const isPlantillaAttendanceReliever = isManningAttendanceRelieverSheet();
  const isEditing = Number.isInteger(rowIndex);
  const isMasterlistEntry = isMasterlist && !isEditing;
  const isMasterlistInactiveEdit = isMasterlist && isEditing &&
    masterlistMode === "inactive";
  const isMasterlistEdit = isMasterlist && isEditing && !isMasterlistInactiveEdit;
  if (
    !canEditManningRows() &&
    !isMasterlistEntry &&
    !isMasterlistEdit &&
    !isMasterlistInactiveEdit &&
    !isIdrEntry &&
    !isLeaveMonitoring
  ) {
    toast("Adding entries is only available on supported editable dashboards.");
    return;
  }
  if (!state.headers.length || state.openingRow || state.savingRow) {
    if (!state.headers.length) toast("Load a sheet with a header row before adding data.");
    return;
  }
  const row = isEditing ? state.rows[rowIndex] : [];
  if (isEditing && !row) return;

  const empCodeColumns = isIdrEntry
    ? []
    : state.headers
      .map((header, index) => normalizeHeader(header) === "empcode" ? index : -1)
      .filter((index) => index >= 0);
  if (!isIdrEntry && empCodeColumns.length !== 1) {
    toast(isLeaveMonitoring
      ? "The LEAVE MONITORING tab must contain exactly one EMPCODE column."
      : isMasterlist
      ? "The MASTERLIST TEMPLATE sheet must contain exactly one EMPCODE column."
      : isPlantillaAttendanceReliever
      ? "The ATTENDANCE RELIEVER tab must contain exactly one EMPCODE column."
      : "The MANNING tab must contain exactly one EMPCODE column.");
    return;
  }
  const empCodeIndex = empCodeColumns[0] ?? -1;
  const empCode = isEditing ? String(row[empCodeIndex] ?? "").trim() : "";
  if (isEditing && !empCode) {
    toast("This row has no EMPCODE. Refresh the table and try again.");
    return;
  }

  clearTimeout(state.rowEmployeeLookupTimer);
  state.rowEmployeeLookupRequest += 1;
  state.editingEmpCode = isEditing ? empCode : null;
  state.editingRowNumber = isLeaveMonitoring && isEditing
    ? state.rowNumbers[rowIndex]
    : null;
  state.masterlistEditMode = isMasterlistInactiveEdit
    ? "inactive"
    : isMasterlistEdit
    ? "active"
    : null;
  state.openingRow = true;
  updateCrudControls();
  els.rowDialog.classList.toggle("masterlist-entry-dialog", isMasterlist);
  els.rowDialog.classList.toggle("idr-entry-dialog", isIdrEntry);
  els.rowAddHeader.classList.toggle("hidden", isEditing);
  els.rowEditHeader.classList.toggle("hidden", !isEditing);
  els.rowDialogTitle.textContent = isEditing
    ? isLeaveMonitoring
      ? "Edit leave entry"
      : isMasterlistInactiveEdit
      ? "Edit inactive details"
      : isMasterlistEdit
      ? "Edit Masterlist entry"
      : "Edit employee"
    : isMasterlistEntry
    ? "Add new entry"
    : isIdrEntry
    ? "Add new entry"
    : isLeaveMonitoring
    ? "Add leave entry"
    : "Add employee";
  if (isEditing) {
    const fullNameIndex = state.headers.findIndex((header) => normalizeHeader(header) === "fullname");
    const fullName = fullNameIndex >= 0 ? String(row[fullNameIndex] ?? "").trim() : "";
    els.rowEmployeeName.textContent = fullName || "Employee details";
    els.rowEmployeeAvatar.textContent = fullName
      .split(/\s+/)
      .filter(Boolean)
      .slice(0, 2)
      .map((part) => part.charAt(0).toUpperCase())
      .join("") || "?";
    els.rowEmployeeCode.textContent = `Employee code: ${empCode}`;
  }
  els.rowHelp.textContent = isLeaveMonitoring
    ? "Enter an EMPCODE to fill in the employee details."
    : !isEditing && isMasterlistEntry
    ? "Fill in the employee fields below."
    : isIdrEntry
    ? "Month is filled from the offense/incident date."
    : "";
  els.saveRowButton.textContent = isEditing
    ? "Save changes"
    : isMasterlistEntry || isIdrEntry || isLeaveMonitoring
    ? "Add entry"
    : "Add employee";
  els.saveRowButton.disabled = true;
  els.rowMessage.textContent = isEditing
    ? ""
    : isLeaveMonitoring
    ? "Enter an EMPCODE to load employee details."
    : isMasterlistEntry
    ? "Loading Masterlist fields..."
    : "Loading dropdown values...";
  els.rowMessage.classList.remove("error");
  els.rowMessage.classList.remove("hidden");
  els.rowFields.replaceChildren();
  els.rowDialog.showModal();

  try {
    let options = { areaAssignments: [], positions: [] };
    let headers = state.headers;
    if (isMasterlistEntry) {
      const result = await api("masterlistFields", {
        sheetName: state.sheetName,
      });
      headers = result.headers;
    } else if (isPlantillaAttendanceReliever) {
      options = {
        areaAssignments: state.manningReferenceAreaOptions,
        positions: state.manningReferencePositionOptions,
      };
    } else if (isIdrEntry) {
      renderIdrEntryFields(headers);
    } else if (
      !isLeaveMonitoring &&
      !isEditing &&
      !isPlantillaCrossTraining
    ) {
      options = await api("options");
    }
    const physicalRowNumber = isEditing ? state.rowNumbers[rowIndex] : null;
    const rawRow = Number.isInteger(physicalRowNumber)
      ? state.rawRows[physicalRowNumber - 1] || []
      : [];
    const masterlistMode = isMasterlistEntry
      ? "entry"
      : isMasterlistInactiveEdit
      ? "inactive"
      : isMasterlistEdit
      ? "edit"
      : "";
    if (isLeaveMonitoring) {
      renderLeaveMonitoringFields(row, rawRow, isEditing);
    } else if (isPlantillaCrossTraining) {
      const formRow = isEditing ? [...row] : [];
      if (isEditing) {
        const empCode = String(row[empCodeIndex] ?? "").trim().toUpperCase();
        const referenceEmployee = state.manningReferenceEmployees.get(empCode);
        const areaIndex = state.headers.findIndex((header) =>
          ["areaassignmentsection", "areaassignment", "area", "section"]
            .includes(normalizeHeader(header))
        );
        const positionIndex = state.headers.findIndex((header) =>
          normalizeHeader(header) === "position"
        );
        if (
          referenceEmployee &&
          areaIndex >= 0 &&
          !String(formRow[areaIndex] ?? "").trim()
        ) {
          formRow[areaIndex] = referenceEmployee.area;
        }
        if (
          referenceEmployee &&
          positionIndex >= 0 &&
          !String(formRow[positionIndex] ?? "").trim()
        ) {
          formRow[positionIndex] = referenceEmployee.position;
        }
      }
      renderPlantillaCrossTrainingFields(formRow, isEditing);
    } else if (isPlantillaAttendanceReliever) {
      renderPlantillaAttendanceRelieverFields(row, isEditing, options);
    } else if (!isIdrEntry) {
      renderEmployeeFields(row, rawRow, options, isEditing, headers, masterlistMode);
    }
    els.rowMessage.textContent = "";
    els.rowMessage.classList.add("hidden");
    els.saveRowButton.disabled = false;
    els.rowFields.querySelector("[data-field]")?.focus();
  } catch (error) {
    els.rowMessage.textContent = error.message ||
      (isMasterlist
        ? "Could not load Masterlist fields."
        : "Could not load dropdown values.");
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("hidden");
  } finally {
    state.openingRow = false;
    updateCrudControls();
  }
}

function renderIdrEntryFields(headers = state.headers) {
  const fieldControls = new Map();
  IDR_ENTRY_FIELDS.forEach((field) => {
    const index = field.aliases
      .map((alias) =>
        headers.findIndex((header) =>
          normalizeHeader(header) === normalizeHeader(alias)
        )
      )
      .find((match) => match >= 0) ?? -1;
    if (index < 0) {
      throw new Error(`The IDR sheet is missing the "${field.label}" column.`);
    }

    const label = document.createElement("label");
    label.textContent = field.label;
    let control;
    if (field.type === "dropdown") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(
          field.field,
          IDR_DROPDOWN_OPTIONS[field.field] || [],
        ),
        "",
        `Select ${field.label}`,
        false,
        field.field,
      );
    } else if (field.type === "textarea") {
      control = document.createElement("textarea");
      control.rows = 3;
      control.maxLength = 5000;
    } else {
      control = document.createElement("input");
      control.type = field.type === "date"
        ? "date"
        : field.type === "number"
        ? "number"
        : "text";
      if (field.type === "number") {
        control.min = "0";
        control.step = "1";
      }
      if (field.field === "emploc") {
        control.placeholder = "Enter EMPLOC to find Full Name";
      }
      if (field.type === "month") {
        control.readOnly = true;
        control.setAttribute("aria-readonly", "true");
      } else if (field.type !== "date") {
        control.maxLength = 5000;
      }
    }
    control.autocomplete = "off";
    control.name = `idr-${field.field}`;
    control.dataset.field = field.field;
    control.dataset.originalValue = "";
    control.required = true;
    const managedDropdown = field.field === "area" || field.field === "position";
    label.appendChild(
      control instanceof HTMLInputElement && control.type === "date"
        ? attachFormattedDatePicker(control, field.label)
        : managedDropdown
        ? addDropdownOptionEditor(control, field.field, field.label)
        : control,
    );
    els.rowFields.appendChild(label);
    fieldControls.set(field.field, control);
  });

  const offenseDate = fieldControls.get("offensedate");
  const month = fieldControls.get("month");
  offenseDate.addEventListener("input", () => {
    const monthNumber = Number(offenseDate.value.slice(5, 7));
    month.value = IDR_MONTH_NAMES[monthNumber - 1] || "";
  });
}

function renderEmployeeFields(
  row,
  rawRow,
  options,
  isEditing,
  headers = state.headers,
  masterlistMode = "",
) {
  const statusOptions = ["ACTIVE", "INACTIVE", "AWOL"];
  const postingOptions = ["POSTING", "NON-POSTING"];
  const isMasterlistEntry = masterlistMode === "entry";
  const isMasterlistEdit = masterlistMode === "edit";
  const isMasterlistInactiveEdit = masterlistMode === "inactive";
  const isMasterlistForm = isMasterlistEntry || isMasterlistEdit ||
    isMasterlistInactiveEdit;
  const manningAddFields = new Set([
    "empcode",
    "status",
    "posting",
    "areaassignmentsection",
    "position",
  ]);
  const editFields = new Set(["status", "lastday", "coorremarks"]);
  let formColumns = headers.map((header, index) => ({ header, index }));
  if (isMasterlistEntry) {
    formColumns = MASTERLIST_NEW_ENTRY_FIELDS.map(({ label, aliases }) => {
      const index = aliases
        .map((alias) =>
          headers.findIndex((header) => normalizeHeader(header) === alias)
        )
        .find((match) => match >= 0) ?? -1;
      if (index < 0) {
        throw new Error(`The MASTERLIST TEMPLATE sheet is missing the ${label} column.`);
      }
      return { header: headers[index], index };
    });
  } else if (isMasterlistEdit) {
    const editableFields = new Set(
      MASTERLIST_EDIT_FIELDS.flat().map(normalizeHeader),
    );
    const readOnlyFields = new Set(
      MASTERLIST_READ_ONLY_EDIT_FIELDS.map(normalizeHeader),
    );
    formColumns = formColumns.filter(({ header }) =>
      editableFields.has(normalizeHeader(header)) ||
      readOnlyFields.has(normalizeHeader(header))
    );
  } else if (isMasterlistInactiveEdit) {
    formColumns = MASTERLIST_INACTIVE_EDIT_FIELDS.map(({ label, aliases }) => {
      const index = aliases
        .map((alias) =>
          headers.findIndex((header) => normalizeHeader(header) === alias)
        )
        .find((match) => match >= 0) ?? -1;
      if (index < 0) {
        throw new Error(`The MASTERLIST TEMPLATE sheet is missing the ${label} column.`);
      }
      return { header: headers[index], index };
    });
    const readOnlyFields = new Set(
      MASTERLIST_READ_ONLY_EDIT_FIELDS.map(normalizeHeader),
    );
    formColumns.push(
      ...headers.flatMap((header, index) =>
        readOnlyFields.has(normalizeHeader(header))
          ? [{ header, index }]
          : []
      ),
    );
  }

  formColumns.forEach(({ header, index }) => {
    const field = isMasterlistForm
      ? normalizeHeader(header)
      : editableFieldName(header);
    const isReadOnlyMasterlistField =
      (isMasterlistEdit || isMasterlistInactiveEdit) &&
      MASTERLIST_READ_ONLY_EDIT_FIELDS.some((item) =>
        normalizeHeader(item) === field
      );
    if (!isMasterlistForm && (isEditing ? !editFields.has(field) : !manningAddFields.has(field))) {
      return;
    }
    const currentValue = String(row[index] ?? "");
    const label = document.createElement("label");
    label.textContent = header || `Column ${index + 1}`;
    let control;
    let dropdownOptionField = field;

    if (field === "empcode") {
      control = document.createElement("input");
      control.type = "text";
      control.maxLength = 100;
      control.required = true;
      control.value = currentValue;
    } else if (
      isMasterlistForm &&
      ["area", "areaassignmentsection", "areaassignment", "section"].includes(field)
    ) {
      dropdownOptionField = "area";
      control = createSelectControl(
        getDashboardDropdownOptionValues("area", MASTERLIST_AREA_OPTIONS),
        currentValue.trim().toUpperCase(),
        "Select area",
        true,
        "area",
      );
    } else if (isMasterlistForm && field === "position") {
      dropdownOptionField = "position";
      control = createSelectControl(
        getDashboardDropdownOptionValues(
          "position",
          MASTERLIST_POSITION_OPTIONS,
        ),
        currentValue.trim().toUpperCase(),
        "Select position",
        true,
        "position",
      );
    } else if (
      isMasterlistForm &&
      ["empstatus", "employeestatus", "employmentstatus", "status"].includes(field)
    ) {
      const currentStatus = currentValue.trim().toUpperCase();
      const statusOptions = getDashboardDropdownOptionValues(
        field,
        MASTERLIST_EMP_STATUS_OPTIONS,
      );
      const selectedStatus = statusOptions.includes(currentStatus)
        ? currentStatus
        : "";
      control = createSelectControl(
        statusOptions,
        selectedStatus,
        "Select employee status",
        true,
        field,
      );
      control.required = isMasterlistEdit;
    } else if (isMasterlistForm) {
      control = document.createElement("input");
      control.type = field.includes("date") ||
          ["birthday", "birthdate", "dob", "dbirth", "dreg", "lastday"].includes(field)
        ? "date"
        : "text";
      control.value = control.type === "date" && isMasterlistEdit
        ? dateInputValue(rawRow[index], currentValue)
        : currentValue;
      control.required = isMasterlistEntry && field === "fullname";
      if (control.type === "text") control.maxLength = 5000;
    } else if (field === "status") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(field, statusOptions),
        currentValue,
        "Select status",
        true,
        field,
      );
    } else if (field === "posting") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(field, postingOptions),
        currentValue,
        "Select posting",
        true,
        field,
      );
    } else if (field === "lastday") {
      control = document.createElement("input");
      control.type = "date";
      control.value = dateInputValue(rawRow[index], currentValue);
    } else if (field === "coorremarks") {
      control = document.createElement("textarea");
      control.rows = 3;
      control.maxLength = 5000;
      control.value = currentValue;
    } else if (field === "areaassignmentsection") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(
          field,
          options.areaAssignments || [],
        ),
        currentValue,
        "Select area assignment",
        false,
        field,
      );
    } else if (field === "position") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(field, options.positions || []),
        currentValue,
        "Select position",
        false,
        field,
      );
    } else {
      control = document.createElement("input");
      control.type = "text";
      control.value = currentValue;
      control.readOnly = true;
    }
    if (isReadOnlyMasterlistField && control instanceof HTMLInputElement) {
      control.readOnly = true;
      control.setAttribute("aria-readonly", "true");
    }

    control.autocomplete = "off";
    control.name = `column-${index}`;
    if (
      (isMasterlistForm && !isReadOnlyMasterlistField) ||
      ["empcode", "status", "posting", "lastday", "coorremarks", "areaassignmentsection", "position"].includes(field)
    ) {
      control.dataset.field = field;
      control.dataset.originalValue = control.value;
    }
    const formattedDatePicker = control instanceof HTMLInputElement &&
        control.type === "date"
      ? attachFormattedDatePicker(control, header)
      : null;
    if (formattedDatePicker) {
      label.appendChild(formattedDatePicker);
    } else if (
      control instanceof HTMLSelectElement ||
      (control instanceof HTMLInputElement && control.list)
    ) {
      label.appendChild(addDropdownOptionEditor(
        control,
        dropdownOptionField,
        header,
      ));
    } else {
      label.appendChild(control);
    }
    if (field === "empcode" && !isEditing && !isMasterlistForm) {
      const fullNamePreview = document.createElement("span");
      fullNamePreview.className =
        "form-message employee-lookup-name hidden";
      fullNamePreview.dataset.employeeLookupName = "";
      label.appendChild(fullNamePreview);
    }
    els.rowFields.appendChild(label);
  });
}

function renderLeaveMonitoringFields(row, rawRow, isEditing) {
  const controls = new Map();
  LEAVE_MONITORING_FIELDS.forEach((definition) => {
    const index = state.headers.findIndex((header) =>
      normalizeHeader(header) === normalizeHeader(definition.label)
    );
    if (index < 0) {
      throw new Error(
        `The LEAVE MONITORING tab is missing the "${definition.label}" column.`,
      );
    }

    const label = document.createElement("label");
    label.textContent = definition.label;
    const currentValue = isEditing ? String(row[index] ?? "") : "";
    let control;
    if (definition.type === "select") {
      control = document.createElement("select");
      const dropdownOptions = definition.field === "leavetype"
        ? getDashboardDropdownOptionValues("leavetype", LEAVE_TYPE_OPTIONS)
        : definition.field === "approvebyint"
        ? getDashboardDropdownOptionValues(
          "approvebyint",
          LEAVE_APPROVER_OPTIONS,
        )
        : LEAVE_MONITORING_STATUS_OPTIONS;
      control.add(new Option(`Select ${definition.label.toLowerCase()}`, ""));
      dropdownOptions.forEach((option) => control.add(new Option(option, option)));
      const matchingOption = dropdownOptions.find((option) =>
        option.toUpperCase() === currentValue.trim().toUpperCase()
      );
      if (currentValue && !matchingOption) {
        control.add(new Option(currentValue, currentValue));
      }
      control.value = matchingOption || currentValue;
    } else if (definition.type === "textarea") {
      control = document.createElement("textarea");
      control.rows = 3;
      control.maxLength = 5000;
      control.value = currentValue;
    } else {
      control = document.createElement("input");
      control.type = definition.type;
      control.value = definition.type === "date" && isEditing
        ? dateInputValue(rawRow[index], currentValue)
        : currentValue;
      if (definition.type === "text") {
        control.maxLength = 5000;
      }
    }
    control.name = `leave-${definition.field}`;
    control.dataset.field = definition.field;
    control.dataset.originalValue = currentValue;
    control.required = Boolean(definition.required);
    control.autocomplete = "off";
    if (definition.readOnly) {
      control.readOnly = true;
      control.setAttribute("aria-readonly", "true");
    }
    const datePicker = control instanceof HTMLInputElement &&
        control.type === "date"
      ? attachFormattedDatePicker(control, definition.label)
      : null;
    if (datePicker) {
      label.appendChild(datePicker);
    } else if (["leavetype", "approvebyint"].includes(definition.field)) {
      label.appendChild(
        addDropdownOptionEditor(control, definition.field, definition.label),
      );
    } else {
      label.appendChild(control);
    }
    els.rowFields.appendChild(label);
    controls.set(definition.field, control);
  });

  const startControl = controls.get("leavestart");
  const endControl = controls.get("leaveend");
  const updateEndDateMinimum = () => {
    endControl.min = startControl.value;
  };
  startControl.addEventListener("change", updateEndDateMinimum);
  updateEndDateMinimum();

  const employeeCodeControl = controls.get("empcode");
  employeeCodeControl.addEventListener("change", () => {
    lookupLeaveMonitoringEmployee(employeeCodeControl, controls);
  });
}

async function lookupLeaveMonitoringEmployee(employeeCodeControl, controls) {
  const empCode = employeeCodeControl.value.trim().toUpperCase();
  const requestId = ++state.leaveEmployeeLookupRequest;
  const isCurrentRequest = () =>
    requestId === state.leaveEmployeeLookupRequest &&
    empCode === employeeCodeControl.value.trim().toUpperCase();
  const employeeFields = ["fullname"];
  if (!empCode) {
    employeeFields.forEach((field) => {
      controls.get(field).value = "";
    });
    els.rowMessage.textContent = "Enter an EMPCODE to load employee details.";
    els.rowMessage.classList.remove("error", "hidden");
    els.saveRowButton.disabled = true;
    return;
  }

  els.rowMessage.textContent = "Looking up employee...";
  els.rowMessage.classList.remove("error", "hidden");
  els.saveRowButton.disabled = true;
  try {
    const result = await api("leaveEmployeeLookup", {
      sheetName: state.sheetName,
      empCode,
    });
    if (!isCurrentRequest()) return;
    if (!result.found) {
      throw new Error(`Employee code "${empCode}" was not found in MASTERLIST TEMPLATE.`);
    }
    controls.get("fullname").value = result.employee.fullname;
    els.rowMessage.textContent = "Employee details loaded.";
    els.rowMessage.classList.remove("error");
    els.rowMessage.classList.remove("hidden");
    els.saveRowButton.disabled = false;
  } catch (error) {
    if (!isCurrentRequest()) return;
    employeeFields.forEach((field) => {
      controls.get(field).value = "";
    });
    els.rowMessage.textContent = error.message || "Could not look up this employee.";
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("hidden");
    els.saveRowButton.disabled = true;
  }
}

function renderPlantillaCrossTrainingFields(row, isEditing) {
  const fieldDefinitions = [
    {
      field: "empcode",
      label: "EMPCODE",
      aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
    },
    {
      field: "status",
      label: "STATUS",
      aliases: ["STATUS"],
      options: getDashboardDropdownOptionValues(
        "status",
        ["ACTIVE", "INACTIVE", "AWOL"],
      ),
      placeholder: "Select status",
      normalizeChoice: true,
    },
    {
      field: "posting",
      label: "POSTING/NON-POSTING",
      aliases: ["POSTING/NON-POSTING", "POSTING"],
      options: getDashboardDropdownOptionValues(
        "posting",
        ["POSTING", "NON-POSTING"],
      ),
      placeholder: "Select posting",
      normalizeChoice: true,
    },
    {
      field: "areaassignmentsection",
      label: "AREA ASSIGNMENT/SECTION",
      aliases: ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
      options: getDashboardDropdownOptionValues(
        "areaassignmentsection",
        state.manningReferenceAreaOptions,
      ),
      placeholder: "Select area assignment",
    },
    {
      field: "position",
      label: "POSITION",
      aliases: ["POSITION"],
      options: getDashboardDropdownOptionValues(
        "position",
        state.manningReferencePositionOptions,
      ),
      placeholder: "Select position",
    },
  ];
  fieldDefinitions.forEach(({
    field,
    label,
    aliases,
    options,
    placeholder,
    normalizeChoice,
  }) => {
    const aliasSet = new Set(aliases.map(normalizeHeader));
    const matchingIndexes = state.headers.flatMap((header, index) =>
      aliasSet.has(normalizeHeader(header)) ? [index] : []
    );
    if (matchingIndexes.length !== 1) {
      throw new Error(
        `The ATTENDANCE CROSS TRAINING tab must contain exactly one ${label} column.`,
      );
    }
    const index = matchingIndexes[0];
    const value = String(row[index] ?? "");
    let control;
    if (field === "empcode") {
      control = document.createElement("input");
      control.type = "text";
      control.maxLength = 100;
      control.value = value;
      control.readOnly = isEditing;
      control.required = !isEditing;
    } else {
      control = createSelectControl(
        options,
        value,
        placeholder,
        Boolean(normalizeChoice),
        field,
      );
      control.required = true;
    }
    control.autocomplete = "off";
    control.name = `column-${index}`;
    control.dataset.field = field;
    control.dataset.originalValue = value;
    const labelElement = document.createElement("label");
    labelElement.textContent = state.headers[index] || label;
    labelElement.appendChild(field === "empcode"
      ? control
      : addDropdownOptionEditor(control, field, label));
    if (field === "empcode" && !isEditing) {
      const preview = document.createElement("span");
      preview.className = "form-message employee-lookup-name hidden";
      preview.dataset.employeeLookupName = "";
      labelElement.appendChild(preview);
    }
    els.rowFields.appendChild(labelElement);
  });

  const fullNameAliases = new Set(
    ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"].map(normalizeHeader),
  );
  const fullNameIndexes = state.headers.flatMap((header, index) =>
    fullNameAliases.has(normalizeHeader(header)) ? [index] : []
  );
  if (fullNameIndexes.length !== 1) {
    throw new Error(
      "The ATTENDANCE CROSS TRAINING tab must contain exactly one FULL NAME column.",
    );
  }
  const fullNameInput = document.createElement("input");
  fullNameInput.type = "hidden";
  fullNameInput.dataset.field = "fullname";
  fullNameInput.dataset.originalValue = String(row[fullNameIndexes[0]] ?? "");
  fullNameInput.value = fullNameInput.dataset.originalValue;
  els.rowFields.appendChild(fullNameInput);
}

function renderPlantillaAttendanceRelieverFields(row, isEditing, options) {
  const findColumn = (aliases, label, required = true) => {
    const aliasSet = new Set(aliases.map(normalizeHeader));
    const indexes = state.headers.flatMap((header, index) =>
      aliasSet.has(normalizeHeader(header)) ? [index] : []
    );
    if (indexes.length > 1 || (required && indexes.length !== 1)) {
      throw new Error(
        `The ATTENDANCE RELIEVER tab must contain ${required ? "exactly one" : "at most one"} ${label} column.`,
      );
    }
    return indexes[0] ?? -1;
  };
  const fieldDefinitions = [
    {
      field: "empcode",
      label: "EMPCODE",
      aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
      type: "text",
    },
    {
      field: "areaassignmentsection",
      label: "AREA ASSIGNMENT/SECTION",
      aliases: ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
      options: getDashboardDropdownOptionValues(
        "areaassignmentsection",
        options.areaAssignments || state.manningReferenceAreaOptions,
      ),
      placeholder: "Select area assignment",
    },
    {
      field: "position",
      label: "POSITION",
      aliases: ["POSITION"],
      options: getDashboardDropdownOptionValues(
        "position",
        options.positions || state.manningReferencePositionOptions,
      ),
      placeholder: "Select position",
    },
  ];
  const statusIndex = findColumn(["STATUS"], "STATUS", false);
  if (statusIndex >= 0) {
    fieldDefinitions.splice(1, 0, {
      field: "status",
      label: "STATUS",
      aliases: ["STATUS"],
      options: getDashboardDropdownOptionValues(
        "status",
        ["ACTIVE", "INACTIVE", "AWOL"],
      ),
      placeholder: "Select status",
      normalizeChoice: true,
    });
  }
  const postingIndex = findColumn(
    ["POSTING/NON-POSTING", "POSTING"],
    "POSTING/NON-POSTING",
    false,
  );
  if (postingIndex >= 0) {
    fieldDefinitions.splice(statusIndex >= 0 ? 2 : 1, 0, {
      field: "posting",
      label: "POSTING/NON-POSTING",
      aliases: ["POSTING/NON-POSTING", "POSTING"],
      options: getDashboardDropdownOptionValues(
        "posting",
        ["POSTING", "NON-POSTING"],
      ),
      placeholder: "Select posting",
      normalizeChoice: true,
    });
  }

  fieldDefinitions.forEach(({
    field,
    label,
    aliases,
    options: fieldOptions,
    placeholder,
    normalizeChoice,
  }) => {
    const index = findColumn(aliases, label);
    const value = String(row[index] ?? "");
    let control;
    if (field === "empcode") {
      control = document.createElement("input");
      control.type = "text";
      control.maxLength = 100;
      control.value = value;
      control.readOnly = isEditing;
      control.required = !isEditing;
    } else {
      control = createSelectControl(
        fieldOptions,
        value,
        placeholder,
        Boolean(normalizeChoice),
        field,
      );
      control.required = true;
    }
    control.autocomplete = "off";
    control.name = `column-${index}`;
    control.dataset.field = field;
    control.dataset.originalValue = value;
    const labelElement = document.createElement("label");
    labelElement.textContent = state.headers[index] || label;
    labelElement.appendChild(field === "empcode"
      ? control
      : addDropdownOptionEditor(control, field, label));
    if (field === "empcode" && !isEditing) {
      const preview = document.createElement("span");
      preview.className = "form-message employee-lookup-name hidden";
      preview.dataset.employeeLookupName = "";
      labelElement.appendChild(preview);
    }
    els.rowFields.appendChild(labelElement);
  });

  if (!isEditing) {
    const fullNameIndex = findColumn(
      ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
      "FULL NAME",
    );
    const fullNameInput = document.createElement("input");
    fullNameInput.type = "hidden";
    fullNameInput.dataset.field = "fullname";
    fullNameInput.dataset.originalValue = "";
    fullNameInput.value = "";
    fullNameInput.name = `column-${fullNameIndex}`;
    els.rowFields.appendChild(fullNameInput);
  }
}

function duplicateEmployeeCodeExists(value) {
  const empCode = String(value ?? "").trim().toUpperCase();
  if (!empCode) return false;
  const empCodeIndex = state.headers.findIndex((header) => normalizeHeader(header) === "empcode");
  return empCodeIndex >= 0 && state.rows.some((row) =>
    String(row[empCodeIndex] ?? "").trim().toUpperCase() === empCode
  );
}

function showDuplicateEmployeeCodeNotice(control, value) {
  control.setAttribute("aria-invalid", "true");
  showNoticeModal(
    `EMPCODE "${value.trim()}" already exists. Data will not be saved.`,
    "Duplicate EMPCODE",
    () => clearDuplicateEmployeeCode(control),
  );
}

function clearDuplicateEmployeeCode(control) {
  control.value = "";
  control.removeAttribute("aria-invalid");
  control.focus();
}

function getDashboardDropdownOptionValues(field, defaults = []) {
  const normalizedField = normalizeHeader(field);
  const hidden = new Set(
    (state.dashboardHiddenDropdownOptions[normalizedField] || []).map((value) =>
      String(value).trim().toUpperCase()
    ),
  );
  const options = new Map();
  [...defaults, ...(state.dashboardDropdownOptions[normalizedField] || [])]
    .forEach((value) => {
      const option = String(value).trim();
      const key = option.toUpperCase();
      if (option && !hidden.has(key) && !options.has(key)) {
        options.set(key, option);
      }
    });
  return [...options.values()];
}

function getDropdownControlOptionValues(control) {
  const options = control instanceof HTMLInputElement && control.list
    ? control.list.options
    : control instanceof HTMLSelectElement
    ? control.options
    : [];
  return [...options]
    .map((option) => option.value.trim())
    .filter(Boolean);
}

function appendDropdownOption(control, value) {
  if (control instanceof HTMLSelectElement) {
    const alreadyExists = [...control.options].some((option) =>
      option.value.trim().toUpperCase() === value.toUpperCase()
    );
    if (alreadyExists) return;
    const option = document.createElement("option");
    option.value = value;
    option.textContent = value;
    option.dataset.sharedDropdownOption = "true";
    control.appendChild(option);
  } else if (control instanceof HTMLInputElement && control.list) {
    const datalist = control.list;
    const alreadyExists = [...datalist.options].some((option) =>
      option.value.trim().toUpperCase() === value.toUpperCase()
    );
    if (alreadyExists) return;
    const option = document.createElement("option");
    option.value = value;
    option.dataset.sharedDropdownOption = "true";
    datalist.appendChild(option);
  }
}

function addDropdownOptionEditor(control, field, label) {
  const normalizedField = normalizeHeader(field);
  control.dataset.dropdownField = normalizedField;
  for (const value of getDashboardDropdownOptionValues(normalizedField)) {
    appendDropdownOption(control, value);
  }

  const wrapper = document.createElement("span");
  wrapper.className = `dropdown-option-control dropdown-option-${normalizedField}`;
  if (control.parentNode) control.replaceWith(wrapper);
  wrapper.appendChild(control);

  const button = document.createElement("button");
  button.className = "dropdown-option-add";
  button.type = "button";
  button.title = `Manage options for ${label}`;
  button.setAttribute("aria-label", `Manage options for ${label}`);
  button.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 5v14M5 12h14"/><path d="M20 3 21 4 13 12 10 13 11 10Z"/></svg>`;
  button.addEventListener("mousedown", (event) => event.preventDefault());
  button.addEventListener("click", (event) => {
    event.preventDefault();
    event.stopPropagation();
    openDropdownOptionsDialog(normalizedField, label, control);
  });
  wrapper.appendChild(button);
  return wrapper;
}

function openDropdownOptionsDialog(field, label, control) {
  if (!state.activeCategory || !state.spreadsheetId) {
    toast("Select a dashboard before managing dropdown options.");
    return;
  }
  state.dropdownOptionContext = {
    category: state.activeCategory,
    spreadsheetId: state.spreadsheetId,
    field,
    label,
    control,
  };
  els.dropdownOptionsTitle.textContent = `Manage ${label} options`;
  els.dropdownOptionsDescription.textContent =
    "Add or remove choices shared by users of this dashboard.";
  els.dropdownOptionsInput.value = "";
  els.dropdownOptionsMessage.textContent = "";
  els.dropdownOptionsMessage.classList.remove("error");
  renderDropdownOptionsList();
  if (!els.dropdownOptionsDialog.open) els.dropdownOptionsDialog.showModal();
  els.dropdownOptionsInput.focus();
}

function renderDropdownOptionsList() {
  const context = state.dropdownOptionContext;
  const options = context
    ? getDropdownControlOptionValues(context.control)
    : [];
  els.dropdownOptionsCount.textContent = String(options.length);
  els.dropdownOptionsList.replaceChildren();
  if (!options.length) {
    const empty = document.createElement("li");
    empty.className = "dropdown-options-empty";
    empty.textContent = "No choices are available. Add an option to get started.";
    els.dropdownOptionsList.appendChild(empty);
    return;
  }
  [...options].sort((first, second) => first.localeCompare(second)).forEach((value) => {
    const item = document.createElement("li");
    item.className = "dropdown-option-item";
    const text = document.createElement("span");
    text.textContent = value;
    const removeButton = document.createElement("button");
    removeButton.className = "dropdown-option-delete";
    removeButton.type = "button";
    removeButton.setAttribute("aria-label", `Delete ${value}`);
    removeButton.title = `Delete ${value}`;
    removeButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M10 11v6M14 11v6"/><path d="m6 7 1 14h10l1-14M9 7V4h6v3"/></svg>`;
    removeButton.addEventListener("click", () =>
      deleteDropdownOption(value, removeButton)
    );
    item.append(text, removeButton);
    els.dropdownOptionsList.appendChild(item);
  });
}

async function saveDropdownOption(event) {
  event.preventDefault();
  const context = state.dropdownOptionContext;
  if (!context || state.savingDropdownOption) return;
  const value = els.dropdownOptionsInput.value.trim().replace(/\s+/g, " ")
    .toUpperCase();
  if (!value) {
    setDropdownOptionsMessage("Enter an option before adding it.", true);
    els.dropdownOptionsInput.focus();
    return;
  }
  if (value.length > 200) {
    setDropdownOptionsMessage("Options can be up to 200 characters.", true);
    els.dropdownOptionsInput.focus();
    return;
  }
  const savedOptions = state.dashboardDropdownOptions[context.field] || [];
  if (savedOptions.some((option) => option.toUpperCase() === value)) {
    setDropdownOptionsMessage(`"${value}" is already a saved custom option.`);
    return;
  }
  const controlOptions = context.control instanceof HTMLSelectElement
    ? [...context.control.options]
    : context.control instanceof HTMLInputElement && context.control.list
    ? [...context.control.list.options]
    : [];
  if (
    controlOptions.some((option) =>
      option.value.trim().toUpperCase() === value &&
      option.dataset.sharedDropdownOption !== "true"
    )
  ) {
    setDropdownOptionsMessage(`"${value}" is already available in this dropdown.`);
    return;
  }
  state.savingDropdownOption = true;
  setDropdownOptionsBusy(true);
  try {
    const result = await api("dropdownOptionAdd", {
      category: context.category,
      spreadsheetId: context.spreadsheetId,
      field: context.field,
      value,
    });
    const savedValue = String(result.value || value);
    if (isCurrentDropdownOptionContext(context)) {
      const currentOptions = state.dashboardDropdownOptions[context.field] || [];
      state.dashboardDropdownOptions[context.field] = [
        ...currentOptions.filter((option) =>
          option.toUpperCase() !== savedValue.toUpperCase()
        ),
        savedValue,
      ];
      state.dashboardHiddenDropdownOptions[context.field] =
        (state.dashboardHiddenDropdownOptions[context.field] || [])
          .filter((option) => option.toUpperCase() !== savedValue.toUpperCase());
      document.querySelectorAll("[data-dropdown-field]").forEach((control) => {
        if (normalizeHeader(control.dataset.dropdownField) === context.field) {
          appendDropdownOption(control, savedValue);
        }
      });
      renderDropdownOptionsList();
    }
    els.dropdownOptionsInput.value = "";
    setDropdownOptionsMessage(`Added "${savedValue}".`);
  } catch (error) {
    setDropdownOptionsMessage(
      error.message || `Could not add an option for ${context.label}.`,
      true,
    );
  } finally {
    state.savingDropdownOption = false;
    setDropdownOptionsBusy(false);
    applyPendingAppUpdate();
  }
}

async function deleteDropdownOption(value, button) {
  const context = state.dropdownOptionContext;
  if (!context || state.savingDropdownOption) return;
  let confirmed = false;
  try {
    confirmed = await confirmModal(
      `Delete "${value}" from this shared dropdown? Existing spreadsheet values will not be changed.`,
    );
  } catch (error) {
    setDropdownOptionsMessage(
      error.message || "Could not confirm deleting this option.",
      true,
    );
    return;
  }
  if (!confirmed) return;
  state.savingDropdownOption = true;
  button.disabled = true;
  setDropdownOptionsBusy(true);
  try {
    await api("dropdownOptionDelete", {
      category: context.category,
      spreadsheetId: context.spreadsheetId,
      field: context.field,
      value,
    });
    if (isCurrentDropdownOptionContext(context)) {
      state.dashboardDropdownOptions[context.field] =
        (state.dashboardDropdownOptions[context.field] || [])
          .filter((option) => option.toUpperCase() !== value.toUpperCase());
      const hiddenOptions = state.dashboardHiddenDropdownOptions[context.field] ||
        [];
      if (!hiddenOptions.some((option) =>
        option.toUpperCase() === value.toUpperCase()
      )) {
        state.dashboardHiddenDropdownOptions[context.field] = [
          ...hiddenOptions,
          value,
        ];
      }
      document.querySelectorAll("[data-dropdown-field]").forEach((control) => {
        if (normalizeHeader(control.dataset.dropdownField) !== context.field) return;
        removeDropdownOption(control, value);
      });
      renderDropdownOptionsList();
    }
    setDropdownOptionsMessage(`Deleted "${value}". Existing spreadsheet values were kept.`);
  } catch (error) {
    setDropdownOptionsMessage(
      error.message || `Could not delete "${value}".`,
      true,
    );
  } finally {
    state.savingDropdownOption = false;
    setDropdownOptionsBusy(false);
    applyPendingAppUpdate();
  }
}

function isCurrentDropdownOptionContext(context) {
  return state.activeCategory === context.category &&
    state.spreadsheetId === context.spreadsheetId &&
    state.dropdownOptionContext?.field === context.field;
}

function removeDropdownOption(control, value) {
  const options = control instanceof HTMLInputElement && control.list
    ? control.list.options
    : control instanceof HTMLSelectElement
    ? control.options
    : [];
  [...options].forEach((option) => {
    if (option.value.trim().toUpperCase() !== value.toUpperCase()) return;
    if (control instanceof HTMLSelectElement && control.value === option.value) {
      control.value = "";
    }
    option.remove();
  });
}

function setDropdownOptionsMessage(message, isError = false) {
  els.dropdownOptionsMessage.textContent = message;
  els.dropdownOptionsMessage.classList.toggle("error", isError);
}

function setDropdownOptionsBusy(isBusy) {
  els.addDropdownOptionButton.disabled = isBusy;
  els.dropdownOptionsInput.disabled = isBusy;
  els.closeDropdownOptionsButton.disabled = isBusy;
  els.doneDropdownOptionsButton.disabled = isBusy;
  els.dropdownOptionsList.querySelectorAll("button").forEach((button) => {
    button.disabled = isBusy;
  });
}

function closeDropdownOptionsDialog() {
  if (state.savingDropdownOption) return;
  if (els.dropdownOptionsDialog.open) els.dropdownOptionsDialog.close();
}

function syncDashboardDropdownControls() {
  document.querySelectorAll("[data-dropdown-field]").forEach((control) => {
    const field = normalizeHeader(control.dataset.dropdownField);
    const options = control instanceof HTMLInputElement && control.list
      ? control.list.options
      : control instanceof HTMLSelectElement
      ? control.options
      : [];
    [...options].forEach((option) => {
      if (option.dataset.sharedDropdownOption === "true") option.remove();
      if (
        (state.dashboardHiddenDropdownOptions[field] || []).some((hidden) =>
          hidden.toUpperCase() === option.value.trim().toUpperCase()
        )
      ) {
        if (
          control instanceof HTMLSelectElement &&
          control.value === option.value
        ) {
          control.value = "";
        }
        option.remove();
      }
    });
    for (const value of getDashboardDropdownOptionValues(field)) {
      appendDropdownOption(control, value);
    }
  });
}

function createSelectControl(
  values,
  currentValue,
  placeholder,
  normalizeChoice = false,
  field = "",
) {
  const select = document.createElement("select");
  const placeholderOption = document.createElement("option");
  placeholderOption.value = "";
  placeholderOption.textContent = placeholder;
  select.appendChild(placeholderOption);
  const normalizedCurrentValue = normalizeChoice ? currentValue.trim().toUpperCase() : currentValue;
  const options = values.map((value) => normalizeChoice ? value.toUpperCase() : value);
  const hiddenOptions = new Set(
    (state.dashboardHiddenDropdownOptions[normalizeHeader(field)] || []).map(
      (value) => value.toUpperCase(),
    ),
  );
  if (
    normalizedCurrentValue &&
    !options.includes(normalizedCurrentValue) &&
    !hiddenOptions.has(normalizedCurrentValue.toUpperCase())
  ) {
    options.push(normalizedCurrentValue);
  }
  [...new Set(options)].forEach((value) => {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = value;
    select.appendChild(option);
  });
  select.value = normalizedCurrentValue;
  return select;
}

function dateInputValue(rawValue, formattedValue) {
  if (typeof rawValue === "number" && Number.isFinite(rawValue)) {
    const timestamp = Date.UTC(1899, 11, 30) + Math.floor(rawValue) * 86_400_000;
    return new Date(timestamp).toISOString().slice(0, 10);
  }
  const value = String(rawValue ?? formattedValue ?? "").trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) return value;
  const parsed = parseDashboardDate(value);
  if (!parsed) return "";
  const pad = (part) => String(part).padStart(2, "0");
  return `${parsed.getUTCFullYear()}-${pad(parsed.getUTCMonth() + 1)}-${pad(parsed.getUTCDate())}`;
}

function attachFormattedDatePicker(input, label = "Date") {
  if (input.parentElement?.classList.contains("date-picker-control")) {
    return input.parentElement;
  }
  const wrapper = document.createElement("span");
  wrapper.className = "date-picker-control";

  const display = document.createElement("input");
  display.type = "text";
  display.className = "date-picker-display";
  display.readOnly = true;
  display.autocomplete = "off";
  display.placeholder = "Select date";
  display.setAttribute("aria-label", `${label} date`);

  const clearButton = document.createElement("button");
  clearButton.className = "date-picker-clear";
  clearButton.type = "button";
  clearButton.setAttribute("aria-label", `Clear ${label.toLowerCase()}`);
  clearButton.title = `Clear ${label.toLowerCase()}`;
  clearButton.textContent = "×";

  const button = document.createElement("button");
  button.className = "date-picker-trigger";
  button.type = "button";
  button.setAttribute("aria-label", `Choose ${label.toLowerCase()}`);
  button.title = `Choose ${label.toLowerCase()}`;
  button.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="5" width="17" height="16" rx="2"/><path d="M7.5 3v4M16.5 3v4M4 9.5h16M8 13h.01M12 13h.01M16 13h.01M8 17h.01M12 17h.01"/></svg>`;

  input.classList.add("date-picker-native");
  input.tabIndex = -1;
  input.setAttribute("aria-hidden", "true");
  input.required = false;
  const openPicker = () => {
    if (input.disabled) return;
    if (typeof input.showPicker === "function") {
      input.showPicker();
    } else {
      input.focus();
      input.click();
    }
  };
  const updateDisplay = () => {
    const formattedValue = formatDatePickerValue(input.value);
    display.value = formattedValue;
    clearButton.hidden = !input.value;
    display.setAttribute(
      "aria-label",
      formattedValue ? `${label}: ${formattedValue}` : `${label} date`,
    );
  };
  display.addEventListener("click", openPicker);
  button.addEventListener("click", openPicker);
  display.addEventListener("keydown", (event) => {
    if (event.key !== "Enter" && event.key !== " ") return;
    event.preventDefault();
    openPicker();
  });
  clearButton.addEventListener("click", () => {
    if (input.disabled) return;
    input.value = "";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
  });
  input.addEventListener("input", updateDisplay);
  input.addEventListener("change", updateDisplay);

  const parent = input.parentNode;
  if (parent) parent.replaceChild(wrapper, input);
  wrapper.append(display, input, clearButton, button);
  updateDisplay();
  return wrapper;
}

function formatDatePickerValue(value) {
  const date = parseDashboardDate(value);
  return date ? formatDashboardDate(date) : "";
}

function syncFormattedDatePicker(input) {
  const wrapper = input.parentElement;
  if (!wrapper?.classList.contains("date-picker-control")) return;
  const display = wrapper.querySelector(".date-picker-display");
  if (display) display.value = formatDatePickerValue(input.value);
}

function momDateInputValue(value, rawValue) {
  const date = parseDashboardDate(value, rawValue);
  if (!date) return "";
  const pad = (part) => String(part).padStart(2, "0");
  return `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())}`;
}

function formatDashboardCell(value, rawValue, header) {
  const text = String(value ?? "");
  const normalizedHeader = normalizeHeader(header);
  if (
    !text.trim() ||
    !(
      normalizedHeader.includes("date") ||
      ["birthday", "birthdate", "dob", "lastday"].includes(normalizedHeader)
    )
  ) {
    return text;
  }

  const date = parseDashboardDate(value, rawValue);
  if (!date) return text;
  return formatDashboardDate(date);
}

function formatDashboardDateLabel(value, rawValue) {
  const date = parseDashboardDate(value, rawValue);
  return date ? formatDashboardDate(date) : String(value ?? "");
}

function parseAttendanceDateHeader(value, rawValue) {
  return parseDashboardDate(value) || parseDashboardDate(rawValue, rawValue);
}

function formatAttendanceDateHeader(value, rawValue) {
  const date = parseAttendanceDateHeader(value, rawValue);
  return date
    ? formatDashboardDate(date)
    : String(value ?? rawValue ?? "");
}

function formatDashboardDate(date) {
  const month = DASHBOARD_MONTH_FORMATTER.format(date).toUpperCase();
  return `${month} ${date.getUTCDate()}, ${date.getUTCFullYear()}`;
}

function parseDashboardDate(value, rawValue) {
  if (typeof rawValue === "number" && Number.isFinite(rawValue)) {
    return new Date(Date.UTC(1899, 11, 30) + Math.floor(rawValue) * 86_400_000);
  }

  const text = String(value ?? rawValue ?? "").trim();
  let match = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:$|[T\s].*)/.exec(text);
  if (match) return createUtcDate(Number(match[1]), Number(match[2]), Number(match[3]));

  match = /^([a-z]+)[\s,./-]+(\d{1,2}),?[\s,./-]+(\d{4})(?:$|\s.*)/i.exec(text);
  if (!match) {
    match = /^(\d{1,2})[\s,./-]+([a-z]+),?[\s,./-]+(\d{4})(?:$|\s.*)/i.exec(text);
  }
  if (match) {
    const monthFirst = /^[a-z]/i.test(match[1]);
    const monthName = (monthFirst ? match[1] : match[2]).toLowerCase();
    const month = DASHBOARD_MONTH_NAMES.findIndex((name) =>
      monthName.length >= 3 && name.startsWith(monthName)
    ) + 1;
    const day = Number(monthFirst ? match[2] : match[1]);
    const year = Number(match[3]);
    if (month) return createUtcDate(year, month, day);
  }

  match = /^(\d{1,2})[/. -](\d{1,2})[/. -](\d{4})(?:$|\s.*)/.exec(text);
  if (match) {
    const first = Number(match[1]);
    const second = Number(match[2]);
    const month = first > 12 ? second : first;
    const day = first > 12 ? first : second;
    return createUtcDate(Number(match[3]), month, day);
  }

  return null;
}

function getSilAnniversaryDate(hireDate, year) {
  const month = hireDate.getUTCMonth() + 1;
  const lastDay = new Date(Date.UTC(year, month, 0)).getUTCDate();
  return createUtcDate(year, month, Math.min(hireDate.getUTCDate(), lastDay));
}

function createUtcDate(year, month, day) {
  const date = new Date(Date.UTC(year, month - 1, day));
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    return null;
  }
  return date;
}

async function saveRow(event) {
  event.preventDefault();
  const isMasterlist = isMasterlistTemplateSheet();
  const isIdrEntry = isIdrSheet() && state.editingEmpCode === null;
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  const isPlantillaCrossTraining = isManningCrossTrainingSheet();
  const isPlantillaAttendanceReliever = isManningAttendanceRelieverSheet();
  const isMasterlistEntry = isMasterlist && state.editingEmpCode === null;
  const isMasterlistInactiveEdit = isMasterlist &&
    state.masterlistEditMode === "inactive";
  const isMasterlistEdit = isMasterlist &&
    state.editingEmpCode !== null &&
    !isMasterlistInactiveEdit;
  if (
    !canEditManningRows() &&
    !isIdrEntry &&
    !isMasterlistEntry &&
    !isMasterlistEdit &&
    !isMasterlistInactiveEdit &&
    !isLeaveMonitoring
  ) {
    toast("Adding entries is only available on the MANNING, ATTENDANCE CROSS TRAINING, ATTENDANCE RELIEVER, MASTERLIST TEMPLATE, or IDR sheet.");
    return;
  }
  if (state.savingRow) return;

  const controls = Array.from(els.rowFields.querySelectorAll("[data-field]"));
  const isEditing = state.editingEmpCode !== null;
  const empCodeControl = controls.find((control) => control.dataset.field === "empcode");
  if (!isEditing && !isIdrEntry && !empCodeControl?.value.trim()) {
    els.rowMessage.textContent = "Enter an EMPCODE before saving.";
    els.rowMessage.classList.add("error");
    return;
  }
  if (isIdrEntry) {
    const missingFields = IDR_ENTRY_FIELDS
      .filter(({ field }) =>
        !controls.find((control) => control.dataset.field === field)?.value.trim()
      )
      .map(({ label }) => label);
    if (missingFields.length) {
      els.rowMessage.textContent =
        `Complete all fields before adding the entry: ${missingFields.join(", ")}.`;
      els.rowMessage.classList.add("error");
      els.rowMessage.classList.remove("hidden");
      return;
    }
  }
  if (
    !isLeaveMonitoring &&
    !isEditing &&
    !isIdrEntry &&
    duplicateEmployeeCodeExists(empCodeControl.value)
  ) {
    showDuplicateEmployeeCodeNotice(empCodeControl, empCodeControl.value);
    return;
  }
  if (isLeaveMonitoring) {
    const missingFields = LEAVE_MONITORING_FIELDS
      .filter(({ field, required }) =>
        required &&
        !controls.find((control) => control.dataset.field === field)?.value.trim()
      )
      .map(({ label }) => label);
    if (missingFields.length) {
      els.rowMessage.textContent =
        `Complete these required fields: ${missingFields.join(", ")}.`;
      els.rowMessage.classList.add("error");
      els.rowMessage.classList.remove("hidden");
      return;
    }
    const leaveStart = parseDashboardDate(
      controls.find((control) => control.dataset.field === "leavestart")?.value,
    );
    const leaveEnd = parseDashboardDate(
      controls.find((control) => control.dataset.field === "leaveend")?.value,
    );
    if (!leaveStart || !leaveEnd || leaveEnd < leaveStart) {
      els.rowMessage.textContent =
        "Enter valid leave dates, with LEAVE END on or after LEAVE START.";
      els.rowMessage.classList.add("error");
      els.rowMessage.classList.remove("hidden");
      return;
    }
  }
  if (
    isPlantillaCrossTraining &&
    !isEditing &&
    [
      "fullname",
      "status",
      "posting",
      "areaassignmentsection",
      "position",
    ].some((field) =>
      !controls.find((control) => control.dataset.field === field)?.value.trim()
    )
  ) {
    els.rowMessage.textContent =
      "Enter an EMPCODE, confirm its FULL NAME from MIKA, and select STATUS, POSTING, AREA, and POSITION before adding the row.";
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("hidden");
    return;
  }
  if (
    isPlantillaAttendanceReliever &&
    !isEditing &&
    [
      "fullname",
      "areaassignmentsection",
      "position",
      ...controls
        .map((control) => control.dataset.field)
        .filter((field) => ["status", "posting"].includes(field)),
    ].some((field) =>
      !controls.find((control) => control.dataset.field === field)?.value.trim()
    )
  ) {
    els.rowMessage.textContent =
      "Enter an EMPCODE, confirm its FULL NAME from MIKA, and select the available employee fields before adding the row.";
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("hidden");
    return;
  }
  const changes = controls
    .filter((control) => !isEditing || control.value !== control.dataset.originalValue)
    .filter((control) => !isMasterlistEntry || control.value.trim())
    .map((control) => ({
      field: control.dataset.field,
      value: control.type === "date"
        ? control.value
        : isLeaveMonitoring &&
            ["leavetype", "approvebyint"].includes(control.dataset.field)
        ? control.value
        : control.value.toUpperCase(),
    }));
  state.savingRow = true;
  els.saveRowButton.disabled = true;
  els.saveRowButton.textContent = "Saving...";
  els.rowMessage.textContent = "";
  els.rowMessage.classList.remove("error");
  try {
    const action = isLeaveMonitoring
      ? isEditing
        ? "leaveRowUpdate"
        : "leaveRowAppend"
      : isIdrEntry
      ? "idrRowAppend"
      : isPlantillaCrossTraining
      ? isEditing
        ? "plantillaRowUpdate"
        : "plantillaRowAppend"
      : isPlantillaAttendanceReliever
      ? isEditing
        ? "attendanceRelieverRowUpdate"
        : "attendanceRelieverRowAppend"
      : isMasterlistEntry
      ? "masterlistRowAppend"
      : isMasterlistInactiveEdit
      ? "masterlistInactiveRowUpdate"
      : isMasterlistEdit
      ? "masterlistRowUpdate"
      : isEditing
      ? "update"
      : "append";
    const result = await api(action, {
      sheetName: state.sheetName,
      rowNumber: isLeaveMonitoring && isEditing
        ? state.editingRowNumber
        : undefined,
      empCode: isEditing
        ? state.editingEmpCode
        : empCodeControl?.value.trim(),
      changes
    });
    if (isEditing && result?.unchanged) {
      if (result.transferRequirements?.length) {
        showNoticeModal(
          `No changes were made. To transfer this row, complete: ${result.transferRequirements.join(", ")}.`,
          "Not transferred",
        );
        return;
      }
      els.rowDialog.close();
      toast("No changes to save.");
      return;
    }
    const refreshed = await loadSheetData();
    els.rowDialog.close();
    if (isMasterlistInactiveEdit) {
      toast(refreshed
        ? "Inactive details updated."
        : "Inactive details saved, but the table could not be refreshed.");
    } else if (isMasterlistEdit) {
      toast(refreshed
        ? "Masterlist entry updated."
        : "Masterlist entry saved, but the table could not be refreshed.");
    } else if (isEditing && result?.transferred) {
      const destinationRow = Number.isInteger(result.destinationRow)
        ? ` (row ${result.destinationRow})`
        : "";
      toast(refreshed
        ? `Employee transferred to the INACTIVE sheet${destinationRow}.`
        : `Employee transferred to the INACTIVE sheet${destinationRow}, but the Manning table could not be refreshed.`);
    } else if (isEditing && result?.transferRequirements?.length) {
      showNoticeModal(
        `Row updated, but not transferred. Complete: ${result.transferRequirements.join(", ")}.`,
        "Not transferred",
      );
    } else if (isLeaveMonitoring) {
      toast(refreshed
        ? (isEditing ? "Leave entry updated." : "Leave entry added.")
        : "Leave entry saved, but the table could not be refreshed.");
    } else if (isIdrEntry) {
      toast(refreshed
        ? "IDR entry added."
        : "IDR entry saved, but the table could not be refreshed.");
    } else if (!isMasterlistEdit) {
      toast(refreshed
        ? (isEditing
          ? "Row updated"
          : isMasterlistEntry
          ? "Masterlist entry added"
          : "Row added")
        : "Row saved, but the table could not be refreshed.");
    }
  } catch (error) {
    if (!isEditing && error.message === "That EMPCODE is already in use.") {
      showDuplicateEmployeeCodeNotice(empCodeControl, empCodeControl.value);
      return;
    }
    const message = error.message || "Could not save this row.";
    els.rowMessage.textContent = message;
    els.rowMessage.classList.add("error");
    showNoticeModal(message, "Save failed");
  } finally {
    state.savingRow = false;
    els.saveRowButton.disabled = false;
    els.saveRowButton.textContent = state.editingEmpCode !== null
      ? "Save changes"
      : isLeaveMonitoringSheet()
      ? "ADD LEAVE ENTRY"
      : isMasterlistTemplateSheet() || isIdrSheet()
      ? "Add entry"
      : "Add employee";
    applyPendingAppUpdate();
  }
}

async function deleteRow(rowIndex) {
  const isPlantillaCrossTraining = isManningCrossTrainingSheet();
  const isPlantillaAttendanceReliever = isManningAttendanceRelieverSheet();
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  if (!canEditManningRows()) {
    toast("Deleting is only available on supported editable dashboards.");
    return;
  }
  if (state.savingRow || state.deletingRow) return;
  const empCodeIndex = state.headers.findIndex((header) => normalizeHeader(header) === "empcode");
  const empCode = String(state.rows[rowIndex]?.[empCodeIndex] ?? "").trim();
  if (empCodeIndex < 0 || !empCode) {
    toast("This employee has no EMPCODE. Refresh the table and try again.");
    return;
  }
  const confirmationMessage = isPlantillaAttendanceReliever ||
      isPlantillaCrossTraining
    ? `Delete the ${isPlantillaAttendanceReliever ? "Attendance Reliever" : "Attendance Cross Training"} data for EMPCODE ${empCode}, starting from column B?`
    : isLeaveMonitoring
    ? `Delete this leave entry for EMPCODE ${empCode}?`
    : `Permanently delete the employee with EMPCODE ${empCode}?`;
  const confirmed = await confirmModal(confirmationMessage);
  if (!confirmed) {
    applyPendingAppUpdate();
    return;
  }
  state.deletingRow = true;
  try {
    await api(
      isPlantillaCrossTraining
        ? "plantillaRowDelete"
        : isPlantillaAttendanceReliever
        ? "attendanceRelieverRowDelete"
        : isLeaveMonitoring
        ? "leaveRowDelete"
        : "delete",
      {
        sheetName: state.sheetName,
        empCode,
        rowNumber: isLeaveMonitoring ? state.rowNumbers[rowIndex] : undefined,
      },
    );
    const refreshed = await loadSheetData();
    toast(refreshed
      ? isLeaveMonitoring
        ? "Leave entry deleted."
        : "Row deleted"
      : isLeaveMonitoring
      ? "Leave entry deleted, but the table could not be refreshed."
      : "Row deleted, but the table could not be refreshed.");
  } catch (error) {
    toast(error.message || "Could not delete this row.");
  } finally {
    state.deletingRow = false;
    applyPendingAppUpdate();
  }
}

async function signOut() {
  const { error } = await window.madamSupabase.auth.signOut();
  if (error) {
    toast(error.message || "Could not sign out.");
    return;
  }
  window.location.replace("./login.html");
}

function openChangePasswordDialog() {
  els.changePasswordForm.reset();
  els.changePasswordMessage.textContent = "";
  els.changePasswordMessage.classList.remove("error", "success");
  els.changePasswordDialog.showModal();
  els.currentPasswordInput.focus();
}

async function changeOwnPassword(event) {
  event.preventDefault();
  els.changePasswordMessage.textContent = "";
  els.changePasswordMessage.classList.remove("error", "success");
  const currentPassword = els.currentPasswordInput.value;
  const newPassword = els.newAccountPasswordInput.value;
  const confirmation = els.confirmAccountPasswordInput.value;
  if (newPassword.length < 6 || newPassword.length > 72) {
    els.changePasswordMessage.textContent =
      "Use a new password with 6–72 characters.";
    els.changePasswordMessage.classList.add("error");
    return;
  }
  if (newPassword !== confirmation) {
    els.changePasswordMessage.textContent =
      "The new passwords do not match.";
    els.changePasswordMessage.classList.add("error");
    return;
  }
  if (newPassword === currentPassword) {
    els.changePasswordMessage.textContent =
      "Choose a new password different from your current password.";
    els.changePasswordMessage.classList.add("error");
    return;
  }
  if (!state.user?.email) {
    els.changePasswordMessage.textContent =
      "Your signed-in account is unavailable. Sign in again and retry.";
    els.changePasswordMessage.classList.add("error");
    return;
  }

  state.changingPassword = true;
  els.submitChangePasswordButton.disabled = true;
  els.cancelChangePasswordButton.disabled = true;
  els.closeChangePasswordButton.disabled = true;
  els.submitChangePasswordButton.textContent = "Updating...";
  try {
    const { error: verificationError } = await window.madamSupabase.auth
      .signInWithPassword({
        email: state.user.email,
        password: currentPassword,
      });
    if (verificationError) {
      if (/invalid login credentials/i.test(verificationError.message)) {
        throw new Error("Your current password is incorrect.");
      }
      throw verificationError;
    }
    const { error: updateError } = await window.madamSupabase.auth.updateUser({
      password: newPassword,
    });
    if (updateError) throw updateError;
    els.changePasswordForm.reset();
    els.changePasswordMessage.textContent = "Your password was updated.";
    els.changePasswordMessage.classList.add("success");
  } catch (error) {
    els.changePasswordMessage.textContent =
      error.message || "Could not update your password.";
    els.changePasswordMessage.classList.add("error");
  } finally {
    state.changingPassword = false;
    els.submitChangePasswordButton.disabled = false;
    els.cancelChangePasswordButton.disabled = false;
    els.closeChangePasswordButton.disabled = false;
    els.submitChangePasswordButton.textContent = "Update password";
    applyPendingAppUpdate();
  }
}

function getMasterlistColumns() {
  return getMappedColumns(MASTERLIST_SUMMARY_COLUMNS);
}

function getTardinessSummaryColumns() {
  return getMappedColumns(TARDINESS_SUMMARY_COLUMNS);
}

function getTardinessColumnIndex(aliases) {
  const normalizedAliases = new Set(aliases.map(normalizeHeader));
  const indexes = state.headers.flatMap((header, index) =>
    normalizedAliases.has(normalizeHeader(header)) ? [index] : []
  );
  return indexes.length === 1 ? indexes[0] : -1;
}

function getAttendanceMasterlistColumns() {
  const columns = getMappedColumns(ATTENDANCE_MASTERLIST_COLUMNS);
  return [...columns, ...getAttendanceVisibleDateColumns()];
}

function isAttendanceCrossTrainingSheet() {
  return isAttendanceDashboard() &&
    normalizeHeader(state.sheetName) === "attendancecrosstraining";
}

function isAttendanceGroupedDateSheet() {
  return isAttendanceDashboard() &&
    ["attendancecrosstraining", "attendancereliever"].includes(
      normalizeHeader(state.sheetName),
    );
}

function getAttendanceDateFields() {
  return normalizeHeader(state.sheetName) === "attendancereliever"
    ? ATTENDANCE_RELIEVER_FIELDS
    : ATTENDANCE_CROSS_TRAINING_FIELDS;
}

function getAttendanceDateSubheaderRowNumber() {
  if (!isAttendanceGroupedDateSheet() || !state.headerRowNumber) return -1;
  const groupedDate = getStructuredAttendanceDateGroups()[0];
  if (groupedDate) return groupedDate.subheaderRowNumber;
  const subheaderRow = state.rawRows[state.headerRowNumber] || [];
  const hasDateSubheaders = getAttendanceDateColumns().some(({ index }) =>
    getAttendanceDateFields().every(({ label, offset }) =>
      normalizeHeader(subheaderRow[index + offset]) === normalizeHeader(label)
    )
  );
  const hasStandaloneSubheaders = Array.from(
    {
      length: Math.max(
        0,
        getAttendanceDateColumnEndIndex() -
          ATTENDANCE_DATE_COLUMN_START_INDEX + 1,
      ),
    },
    (_, offset) => offset + ATTENDANCE_DATE_COLUMN_START_INDEX,
  ).some((index) =>
    getAttendanceDateFields().every(({ label, offset }) =>
      normalizeHeader(subheaderRow[index + offset]) === normalizeHeader(label)
    )
  );
  return hasDateSubheaders || hasStandaloneSubheaders
    ? state.headerRowNumber + 1
    : -1;
}

function getAttendanceDateColumnEndIndex() {
  let lastColumnIndex = Math.max(
    ATTENDANCE_DATE_COLUMN_START_INDEX - 1,
    state.headers.length - 1,
  );
  const rowsToScan = Math.min(
    Math.max(state.displayRows.length, state.rawRows.length),
    50,
  );
  for (let rowIndex = 0; rowIndex < rowsToScan; rowIndex += 1) {
    lastColumnIndex = Math.max(
      lastColumnIndex,
      (state.displayRows[rowIndex] || []).length - 1,
      (state.rawRows[rowIndex] || []).length - 1,
    );
  }
  return lastColumnIndex;
}

function getAttendanceDateColumns() {
  const rawHeaderRow = state.rawRows[state.headerRowNumber - 1] || [];
  const firstDateColumnIndex = isAttendanceGroupedDateSheet()
    ? ATTENDANCE_DATE_COLUMN_START_INDEX
    : 5;
  const lastDateColumnIndex = isAttendanceGroupedDateSheet()
    ? getAttendanceDateColumnEndIndex()
    : ATTENDANCE_MAX_COLUMN_INDEX;
  const baseColumnIndexes = new Set(
    getMappedColumns(ATTENDANCE_MASTERLIST_COLUMNS)
      .map((column) => column.index)
      .filter((index) => index >= 0),
  );
  return state.headers.flatMap((label, index) => {
    if (
      baseColumnIndexes.has(index) ||
      index < firstDateColumnIndex ||
      index > lastDateColumnIndex
    ) {
      return [];
    }
    const date = parseAttendanceDateHeader(label, rawHeaderRow[index]);
    if (!date) return [];
    return [{
      label,
      index,
      date,
      isoDate: date.toISOString().slice(0, 10),
    }];
  });
}

function getStructuredAttendanceDateGroups() {
  if (!isAttendanceGroupedDateSheet()) return [];
  const groups = [];
  const rowsToScan = Math.min(state.rawRows.length - 1, 50);
  for (let rowIndex = 0; rowIndex < rowsToScan; rowIndex += 1) {
    const dateRow = state.displayRows[rowIndex] || [];
    const rawDateRow = state.rawRows[rowIndex] || [];
    const subheaderRow = state.displayRows[rowIndex + 1] || [];
    for (
      let index = ATTENDANCE_DATE_COLUMN_START_INDEX;
      index <= getAttendanceDateColumnEndIndex();
      index += 1
    ) {
      const rawValue = rawDateRow[index];
      const label = String(dateRow[index] ?? rawValue ?? "");
      const date = parseAttendanceDateHeader(dateRow[index], rawValue);
      if (!date) continue;
      const attendanceDateFields = getAttendanceDateFields();
      const hasDateSubheaders = attendanceDateFields.every(
        ({ label, offset }) =>
          normalizeHeader(subheaderRow[index + offset]) ===
            normalizeHeader(label),
      );
      if (!hasDateSubheaders) continue;
      groups.push({
        label,
        rawValue,
        index,
        date,
        isoDate: date.toISOString().slice(0, 10),
        subheaderRowNumber: rowIndex + 2,
        columns: attendanceDateFields.map((field) => ({
          label,
          rawValue,
          index: index + field.offset,
          date,
          isoDate: date.toISOString().slice(0, 10),
          field: field.field,
          fieldLabel: field.label,
          groupStartIndex: index,
        })),
      });
    }
  }
  return groups;
}

function getAttendanceDateGroups() {
  if (!isAttendanceGroupedDateSheet() || !state.headerRowNumber) return [];
  const groups = getStructuredAttendanceDateGroups();
  const structuredIndexes = new Set(groups.map(({ index }) => index));
  const rawHeaderRow = state.rawRows[state.headerRowNumber - 1] || [];
  const legacyGroups = getAttendanceDateColumns()
    .filter(({ index }) => !structuredIndexes.has(index))
    .map((dateColumn) => ({
      ...dateColumn,
      rawValue: rawHeaderRow[dateColumn.index],
      columns: [{
        ...dateColumn,
        field: "astat",
        fieldLabel: "A.STAT",
        groupStartIndex: dateColumn.index,
      }],
    }));
  return [...groups, ...legacyGroups];
}

function getAttendanceVisibleDateGroups() {
  const fromDate = parseDashboardDate(
    els.attendanceFromDate.value,
    els.attendanceFromDate.value,
  );
  const toDate = parseDashboardDate(
    els.attendanceToDate.value,
    els.attendanceToDate.value,
  );
  if (!fromDate && !toDate) return [];

  if (fromDate && toDate && fromDate > toDate) return [];
  const existingDateGroups = getAttendanceDateGroups();
  const matchesRange = (date) =>
    (!fromDate || date >= fromDate) && (!toDate || date <= toDate);
  return existingDateGroups
    .filter(({ date }) => matchesRange(date))
    .sort((first, second) => first.date - second.date);
}

function getAttendanceVisibleDateColumns() {
  if (isAttendanceGroupedDateSheet()) {
    return getAttendanceVisibleDateGroups().flatMap(({ columns }) => columns);
  }

  const existingDateColumns = getAttendanceDateColumns();
  const fromDate = parseDashboardDate(
    els.attendanceFromDate.value,
    els.attendanceFromDate.value,
  );
  const toDate = parseDashboardDate(
    els.attendanceToDate.value,
    els.attendanceToDate.value,
  );
  if (!fromDate && !toDate) return [];

  const matchesRange = (date) =>
    (!fromDate || date >= fromDate) && (!toDate || date <= toDate);
  return existingDateColumns.filter(({ date }) => matchesRange(date)).map(
    (column) => ({
      ...column,
      field: "astat",
      fieldLabel: "A.STAT",
      groupStartIndex: column.index,
    }),
  );
}

function renderAttendanceSummaryCounts(counts) {
  const fragment = document.createDocumentFragment();
  ATTENDANCE_SUMMARY_ROWS.forEach(({ label }) => {
    const count = counts.get(label) || 0;
    const row = document.createElement("tr");
    const statusCell = document.createElement("th");
    statusCell.scope = "row";
    statusCell.textContent = label;
    const countCell = document.createElement("td");
    countCell.textContent = String(count);
    row.append(statusCell, countCell);
    fragment.appendChild(row);
  });
  els.attendanceSummaryBody.replaceChildren(fragment);
  const total = ATTENDANCE_SUMMARY_ROWS
    .filter(({ status }) => status)
    .reduce((sum, { label }) => sum + (counts.get(label) || 0), 0);
  els.attendanceSummaryTotal.textContent = String(total);
}

function countAttendanceSummaryRows(
  rows,
  dateColumns,
  fromDate,
  toDate,
  shiftIndex,
  employeeIndex,
) {
  const counts = new Map(ATTENDANCE_SUMMARY_ROWS.map(({ label }) => [label, 0]));
  const matchingDateColumns = dateColumns.filter(({ date }) =>
    (!fromDate || date >= fromDate) && (!toDate || date <= toDate)
  );
  const recognizedStatuses = new Set(
    REPORT_STATUS_LEGEND.map(({ code }) =>
      code.replace(/\s+/g, " ").trim().toUpperCase()
    ),
  );
  const dailyTotalsByStatus = new Map(
    ATTENDANCE_SUMMARY_ROWS.filter(({ status }) => status).map(
      ({ label, status }) => [status, label],
    ),
  );

  rows.forEach((row) => {
    const shift = shiftIndex >= 0
      ? String(row[shiftIndex] ?? "").trim().toUpperCase()
      : "";
    if (
      counts.has(shift) &&
      employeeIndex >= 0 &&
      String(row[employeeIndex] ?? "").trim()
    ) {
      counts.set(shift, counts.get(shift) + 1);
    }
    matchingDateColumns.forEach(({ index }) => {
      const rawStatus = String(row[index] ?? "")
        .trim()
        .replace(/\s+/g, " ")
        .toUpperCase();
      const status = rawStatus === "✓" ? "√" : rawStatus;
      if (!recognizedStatuses.has(status)) return;
      const dailyTotal = dailyTotalsByStatus.get(status);
      if (dailyTotal) {
        counts.set(dailyTotal, counts.get(dailyTotal) + 1);
      }
    });
  });
  return { counts, matchingDateColumnCount: matchingDateColumns.length };
}

function loadAttendanceSummary() {
  state.isAttendanceSummaryLoading = true;
  els.attendanceSummaryButton.disabled = true;
  els.attendanceSummaryNotice.textContent = "";
  els.attendanceSummaryNotice.hidden = true;
  renderAttendanceSummaryCounts(
    new Map(ATTENDANCE_SUMMARY_ROWS.map(({ label }) => [label, 0])),
  );

  try {
    const selectedDate = parseDashboardDate(
      els.attendanceSummaryDate.value,
      els.attendanceSummaryDate.value,
    );
    const fromDate = selectedDate || parseDashboardDate(
      els.attendanceFromDate.value,
      els.attendanceFromDate.value,
    );
    const toDate = selectedDate || parseDashboardDate(
      els.attendanceToDate.value,
      els.attendanceToDate.value,
    );
    let rangeLabel = "all available dates";
    if (selectedDate) {
      rangeLabel = formatDashboardDate(selectedDate);
    } else if (fromDate || toDate) {
      rangeLabel = `${els.attendanceFromDate.value || "earliest"} to ${
        els.attendanceToDate.value || "latest"
      }`;
    }

    if (fromDate && toDate && fromDate > toDate) {
      els.attendanceSummaryNotice.textContent =
        "The From date must be on or before the To date.";
      els.attendanceSummaryNotice.hidden = false;
      return;
    }

    const mappedColumns = getMappedColumns(ATTENDANCE_MASTERLIST_COLUMNS);
    const shiftIndex = mappedColumns.find((column) =>
      column.label === "SHIFT"
    )?.index ?? -1;
    const employeeCodeIndex = mappedColumns.find((column) =>
      column.label === "EMPCODE"
    )?.index ?? -1;
    const fullNameIndex = mappedColumns.find((column) =>
      column.label === "FULL NAME"
    )?.index ?? -1;
    const employeeIndex = employeeCodeIndex >= 0
      ? employeeCodeIndex
      : fullNameIndex;
    const { counts, matchingDateColumnCount } = countAttendanceSummaryRows(
      state.rows,
      getAttendanceDateColumns(),
      fromDate,
      toDate,
      shiftIndex,
      employeeIndex,
    );
    renderAttendanceSummaryCounts(counts);
    const activeSource = getActiveSource();
    const sourceLabel = [
      activeSource?.spreadsheetName,
      state.sheetName,
    ].filter(Boolean).join(" / ") || "the selected Attendance sheet";
    if (!matchingDateColumnCount) {
      els.attendanceSummaryNotice.textContent =
        `No attendance date columns found for ${rangeLabel} on ${sourceLabel}.`;
      els.attendanceSummaryNotice.hidden = false;
    } else if (shiftIndex < 0 || employeeIndex < 0) {
      els.attendanceSummaryNotice.textContent =
        "SHIFT or employee column not found; AM/PM counts are zero.";
      els.attendanceSummaryNotice.hidden = false;
    }
  } finally {
    state.isAttendanceSummaryLoading = false;
    els.attendanceSummaryButton.disabled =
      !state.sources.some((source) =>
        dashboardKey(source.category) === "attendance"
      );
    applyPendingAppUpdate();
  }
}

function updateAttendanceDateDefaults() {
  if (!isAttendanceDashboard()) return;
  if (els.attendanceFromDate.value && els.attendanceToDate.value) return;
  const today = new Date();
  let fromDate = new Date(Date.UTC(
    today.getFullYear(),
    today.getMonth(),
    today.getDate(),
  ));
  let toDate = new Date(fromDate);
  toDate.setUTCDate(toDate.getUTCDate() + 6);
  const sortedDates = [...new Set(
    getAttendanceDateColumns().map(({ date }) => date.getTime()),
  )].map((time) => new Date(time)).sort((first, second) => first - second);
  const hasAvailableDatesInRange = sortedDates.some((date) =>
    date >= fromDate && date <= toDate
  );
  if (sortedDates.length && !hasAvailableDatesInRange) {
    fromDate = sortedDates.find((date) => date >= fromDate) ||
      sortedDates[sortedDates.length - 1];
    toDate = new Date(fromDate);
    toDate.setUTCDate(toDate.getUTCDate() + 6);
  }
  const formatInputDate = (date) => {
    const pad = (part) => String(part).padStart(2, "0");
    return `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())}`;
  };
  els.attendanceFromDate.value = formatInputDate(fromDate);
  els.attendanceToDate.value = formatInputDate(toDate);
  syncFormattedDatePicker(els.attendanceFromDate);
  syncFormattedDatePicker(els.attendanceToDate);
}

function getSilColumns() {
  const columns = getMappedColumns(SIL_SUMMARY_COLUMNS);
  const rateColumn = columns.find((column) => column.label === "RATE");
  if (!rateColumn || rateColumn.index < 0) return columns;
  return [
    ...columns,
    { label: "AMOUNT", index: rateColumn.index, calculation: "sil-amount" }
  ];
}

function calculateSilAmount(value, rawValue) {
  const amount = getSilAmountValue(value, rawValue);
  if (amount === null) return "";
  return new Intl.NumberFormat("en-US", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }).format(amount);
}

function getSilAmountValue(value, rawValue) {
  const rate = getSilRateValue(value, rawValue);
  return rate === null ? null : rate * 5;
}

function getSilRateValue(value, rawValue) {
  const rateValue = typeof rawValue === "number"
    ? rawValue
    : String(value ?? "").replace(/,/g, "").trim();
  if (rateValue === "") return null;
  const rate = typeof rateValue === "number" ? rateValue : Number(rateValue);
  return Number.isFinite(rate) ? rate : null;
}

function getSilReportFileName() {
  const month = els.silMonthSelect.value
    ? `-${els.silMonthSelect.selectedOptions[0].textContent}`
    : "";
  const year = els.silYearSelect.value ? `-${els.silYearSelect.value}` : "";
  return `SIL-Report${month}${year}`;
}

function printSilReport() {
  if (!isSilMasterlistSheet()) return;
  const originalTitle = document.title;
  document.title = getSilReportFileName();
  try {
    window.print();
  } finally {
    document.title = originalTitle;
  }
}

function downloadSilExcel() {
  if (!isSilMasterlistSheet()) return;
  const columns = getVisibleColumns().filter((column) => column.index >= 0);
  const rows = filteredRows();
  const xmlEscape = (value) => String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
  const cell = (value, type = "String") =>
    `<Cell><Data ss:Type="${type}">${xmlEscape(value)}</Data></Cell>`;
  const reportPeriod = [
    "SIL REPORT",
    `Month: ${els.silMonthSelect.selectedOptions[0].textContent}`,
    `Year: ${els.silYearSelect.value || "All years"}`,
    `Total Amount: ${els.silTotalAmount.textContent}`
  ].join(" | ");
  const xmlRows = [
    `<Row><Cell ss:MergeAcross="${Math.max(columns.length - 1, 0)}"><Data ss:Type="String">${xmlEscape(reportPeriod)}</Data></Cell></Row>`,
    `<Row>${columns.map((column) => cell(column.label)).join("")}</Row>`,
    ...rows.map((row) => {
      const rowIndex = getStateRowIndex(row);
      const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
      return `<Row>${columns.map((column) => {
        if (column.calculation === "sil-amount") {
          const amount = getSilAmountValue(row[column.index], rawRow[column.index]);
          return amount === null ? cell("") : cell(amount, "Number");
        }
        if (column.label === "RATE") {
          const rate = getSilRateValue(row[column.index], rawRow[column.index]);
          return rate === null
            ? cell(formatDashboardCell(row[column.index], rawRow[column.index], state.headers[column.index]))
            : cell(rate, "Number");
        }
        return cell(formatDashboardCell(
          row[column.index],
          rawRow[column.index],
          state.headers[column.index],
        ));
      }).join("")}</Row>`;
    }),
    `<Row>${columns.map((column, index) => {
      if (column.calculation === "sil-amount") {
        return cell(calculateSilReportTotal(rows), "Number");
      }
      return cell(index === 0 ? "TOTAL AMOUNT" : "");
    }).join("")}</Row>`
  ].join("");
  const workbook = `<?xml version="1.0" encoding="UTF-8"?><?mso-application progid="Excel.Sheet"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="SIL Report"><Table>${xmlRows}</Table></Worksheet></Workbook>`;
  const blob = new Blob([workbook], { type: "application/vnd.ms-excel;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `${getSilReportFileName()}.xls`;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 0);
}

function getMappedColumns(columns) {
  return columns.map(({ label, aliases }) => ({
    label,
    index: aliases
      .map((alias) => state.headers.findIndex((header) => normalizeHeader(header) === normalizeHeader(alias)))
      .find((index) => index >= 0) ?? -1
  }));
}

function getEmployeeSummaryColumns() {
  return EMPLOYEE_SUMMARY_HEADERS
    .map((label) => ({
      label: state.headers.find((header) => normalizeHeader(header) === normalizeHeader(label)),
      index: state.headers.findIndex((header) => normalizeHeader(header) === normalizeHeader(label))
    }))
    .filter((column) => column.index >= 0);
}

function getVisibleColumns() {
  if (isLeaveMonitoringSheet()) {
    return getMappedColumns([
      { label: "NO", aliases: ["NO"] },
      { label: "EMPCODE", aliases: ["EMPCODE"] },
      { label: "FULLNAME", aliases: ["FULLNAME", "FULL NAME"] },
      { label: "SECTION BLDG", aliases: ["SECTION BLDG"] },
      { label: "POSITION", aliases: ["POSITION"] },
      { label: "LEAVE TYPE", aliases: ["LEAVE TYPE"] },
      { label: "RELIEVER BY", aliases: ["RELIEVER BY"] },
      { label: "LEAVE START", aliases: ["LEAVE START"] },
      { label: "STATUS", aliases: ["STATUS"] },
    ]).filter((column) => column.index >= 0);
  }
  if (isIdrSheet()) {
    return getMappedColumns(IDR_TABLE_COLUMNS).filter((column) =>
      column.index >= 0
    );
  }
  if (isSilMasterlistSheet() || isReportsSilSheet()) {
    return getSilColumns().filter((column) => column.index >= 0);
  }
  if (isReportsMainFileReportSheet()) {
    return getReportsVisibleColumns();
  }
  if (isTardinessSummaryDashboard()) {
    return getTardinessSummaryColumns().filter((column) => column.index >= 0);
  }
  if (isAttendanceDashboard()) {
    return getAttendanceMasterlistColumns().filter((column) => column.index >= 0);
  }
  if (isMasterlistDashboard()) {
    return getMasterlistColumns().filter((column) => column.index >= 0);
  }
  if (
    state.activeDashboard === "manning" &&
    !isManningConsolidatedSheet()
  ) {
    return getEmployeeSummaryColumns();
  }
  if (!isEmployeeSummarySheet()) {
    return state.headers.map((label, index) => ({ index, label }));
  }
  return getEmployeeSummaryColumns();
}

function isManningSheet() {
  const sheetName = normalizeHeader(state.sheetName);
  return state.activeDashboard === "manning" &&
    (sheetName === "manning" || sheetName === "manningsheet");
}

function isManningCrossTrainingSheet() {
  return state.activeDashboard === "manning" &&
    normalizeHeader(getActiveSource()?.spreadsheetName) === "mainfile" &&
    normalizeHeader(state.sheetName) === "attendancecrosstraining";
}

function isManningAttendanceRelieverSheet() {
  return state.activeDashboard === "manning" &&
    normalizeHeader(getActiveSource()?.spreadsheetName) === "mainfile" &&
    normalizeHeader(state.sheetName) === "attendancereliever";
}

function canEditManningRows() {
  return isManningSheet() || isManningCrossTrainingSheet() ||
    isManningAttendanceRelieverSheet() || isLeaveMonitoringSheet();
}

function getManningReferenceSource() {
  return state.sources.find((source) =>
    dashboardKey(source.category) === "manning" &&
    normalizeHeader(source.spreadsheetName) === "fgfgsandovaltransport" &&
    source.allowedSheets.some((name) =>
      ["manning", "manningsheet"].includes(normalizeHeader(name))
    )
  );
}

function isManningConsolidatedSheet() {
  return state.activeDashboard === "manning" &&
    ["consolidated", "consolidatedsheet", "mainconsolidated", "mainconsolidatedsheet"]
      .includes(normalizeHeader(state.sheetName));
}

function isMasterlistDashboard() {
  return state.activeDashboard === "masterlist";
}

function isMasterlistTemplateSheet() {
  return isMasterlistDashboard() &&
    normalizeHeader(state.sheetName) === "masterlisttemplate";
}

function isSilMasterlistSource() {
  const source = getActiveSource();
  return state.activeDashboard === "sil" &&
    normalizeHeader(source?.spreadsheetName) === normalizeHeader(SIL_SPREADSHEET_NAME);
}

function isMainFileSource() {
  const source = getActiveSource();
  return normalizeHeader(source?.spreadsheetName) === "mainfile";
}

function isAttendanceDashboard() {
  return state.activeDashboard === "attendance";
}

function isLeaveMonitoringSheet() {
  return dashboardKey(state.activeDashboard) === "leave monitoring" &&
    normalizeHeader(state.sheetName) === "leavemonitoring";
}

function isReportsMasterlistSource() {
  const source = getActiveSource();
  return state.activeDashboard === "others" &&
    normalizeHeader(source?.spreadsheetName) ===
      normalizeHeader(MEMBER_REPORT_SPREADSHEET_NAME);
}

function isReportsMasterlistTemplate() {
  return isReportsMasterlistSource() &&
    normalizeHeader(state.sheetName) === "masterlisttemplate";
}

function isReportsMasterlistMemberSheet() {
  return isReportsMasterlistTemplate() || isReportsSilSheet();
}

function updateMemberReportVisibility() {
  const isMemberReport = isReportsMasterlistMemberSheet();
  const isMasterlistTemplate = isMasterlistTemplateSheet();
  if (!isMasterlistTemplate) {
    state.masterlistSummaryOpen = false;
    state.masterlistAttritionOpen = false;
  }
  const isMasterlistSummary =
    state.masterlistSummaryOpen && isMasterlistTemplate;
  const isMasterlistAttrition =
    state.masterlistAttritionOpen && isMasterlistTemplate;
  const isReportsSil = isReportsSilSheet();
  els.memberReportView.classList.toggle(
    "hidden",
    !isMemberReport && !isMasterlistSummary,
  );
  els.masterlistSummaryToolbar.classList.toggle("hidden", !isMasterlistSummary);
  els.masterlistAttritionView.classList.toggle("hidden", !isMasterlistAttrition);
  els.reportsSilChartPanel.classList.toggle("hidden", !isReportsSil);
  els.tableCard.classList.toggle(
    "hidden",
    isMemberReport || isMasterlistSummary || isMasterlistAttrition || isReportsSil,
  );
}

function updateSectionFilterOptions() {
  const previousValue = els.sectionFilterSelect.value;
  els.sectionFilterSelect.innerHTML = "";

  const sectionIndex = getSectionFilterColumnIndex();
  const showFilter = sectionIndex >= 0;
  els.sectionFilterLabel.classList.toggle("hidden", !showFilter);
  if (sectionIndex < 0) {
    setSelectPlaceholder(els.sectionFilterSelect, "No area/section column");
    return;
  }

  const sectionValues = new Map();
  state.rows.forEach((row) => {
    const section = getDisplayedAreaAssignment(row, sectionIndex)
      .trim()
      .replace(/\s+/g, " ");
    const key = section.toLocaleLowerCase();
    if (section && !sectionValues.has(key)) sectionValues.set(key, section);
  });
  const sections = [...sectionValues.values()].sort((a, b) =>
    a.localeCompare(b, undefined, { sensitivity: "base" })
  );
  const allOption = document.createElement("option");
  allOption.value = "";
  allOption.textContent = "All areas/sections";
  els.sectionFilterSelect.appendChild(allOption);
  sections.forEach((section) => {
    const option = document.createElement("option");
    option.value = section;
    option.textContent = section;
    els.sectionFilterSelect.appendChild(option);
  });
  els.sectionFilterSelect.disabled = false;
  els.sectionFilterSelect.value = sections.find((section) =>
    section.toLowerCase() === previousValue.toLowerCase()
  ) || "";
}

function getAreaAssignmentColumnIndex() {
  return getAreaAssignmentColumnIndexFor(state.headers);
}

function getSectionFilterColumnIndex() {
  const isGroupedAttendanceSheet = isAttendanceGroupedDateSheet();
  return isMainFileSource() && !isGroupedAttendanceSheet
    ? getAreaAssignmentColumnIndex()
    : -1;
}

function getDisplayedAreaAssignment(row, sectionIndex = getAreaAssignmentColumnIndex()) {
  return getDisplayedCrossTrainingFieldValue(
    row,
    sectionIndex,
    "areaassignmentsection",
  );
}

function getDisplayedCrossTrainingFieldValue(row, columnIndex, field) {
  const value = String(row[columnIndex] ?? "");
  if (!isManningCrossTrainingSheet() || value.trim()) return value;
  const empCodeIndex = state.headers.findIndex((header) =>
    ["empcode", "employeecode", "employeeno"].includes(normalizeHeader(header))
  );
  const empCode = empCodeIndex >= 0
    ? String(row[empCodeIndex] ?? "").trim().toUpperCase()
    : "";
  const referenceEmployee = state.manningReferenceEmployees.get(empCode);
  return field === "areaassignmentsection"
    ? referenceEmployee?.area || value
    : field === "position"
    ? referenceEmployee?.position || value
    : value;
}

function getAreaAssignmentColumnIndexFor(headers) {
  const aliases = [
    "AREA ASSIGNMENT/SECTION",
    "AREA ASSIGNMENT",
    "SECTION",
    "AREA",
  ];
  return aliases
    .map((alias) =>
      headers.findIndex((header) =>
        normalizeHeader(header) === normalizeHeader(alias)
      )
    )
    .find((index) => index >= 0) ?? -1;
}

function normalizeAreaAssignment(value) {
  return String(value ?? "").trim().replace(/\s+/g, " ").toLocaleLowerCase();
}

function updateReportsDateFilterVisibility() {
  const showFilters = isReportsMainFileReportSheet();
  els.reportsFromDateLabel.classList.toggle("hidden", !showFilters);
  els.reportsToDateLabel.classList.toggle("hidden", !showFilters);
}

function isReportsMainFileReportSheet() {
  return state.activeDashboard === "others" &&
    isMainFileSource() &&
    normalizeHeader(state.sheetName) === "report";
}

function getReportsDateColumns() {
  const rawHeaderRow = state.rawRows[state.headerRowNumber - 1] || [];
  return state.headers.flatMap((label, index) => {
    if (
      index < REPORT_DATE_COLUMN_START_INDEX ||
      index > REPORT_DATE_COLUMN_END_INDEX
    ) return [];
    const date = parseDashboardDate(label, rawHeaderRow[index]);
    return date ? [{ label, index, date }] : [];
  });
}

function getReportsVisibleColumns() {
  const columns = state.headers.map((label, index) => ({ index, label }));
  if (!els.reportsFromDate.value && !els.reportsToDate.value) return columns;

  const dateColumns = getReportsDateColumns();
  const dateColumnIndices = new Set(dateColumns.map((column) => column.index));
  const selectedDateColumnIndices = new Set(
    getSelectedReportsDateColumns().map((column) => column.index),
  );
  return columns.filter((column) =>
    !dateColumnIndices.has(column.index) ||
    selectedDateColumnIndices.has(column.index)
  );
}

function getSelectedReportsDateColumns() {
  const dateColumns = getReportsDateColumns();
  const fromDate = parseDashboardDate(
    els.reportsFromDate.value,
    els.reportsFromDate.value,
  );
  const toDate = parseDashboardDate(
    els.reportsToDate.value,
    els.reportsToDate.value,
  );
  return dateColumns.filter(({ date }) =>
    (!fromDate || date >= fromDate) &&
    (!toDate || date <= toDate)
  );
}

function isSilMasterlistSheet() {
  return isSilMasterlistSource() &&
    normalizeHeader(state.sheetName) === normalizeHeader(SIL_SHEET_NAME);
}

function isReportsSilSheet() {
  return isReportsMasterlistSource() &&
    normalizeHeader(state.sheetName) === normalizeHeader(SIL_SHEET_NAME);
}

function isConsolidatedSheet() {
  const sheetName = normalizeHeader(state.sheetName);
  return sheetName === "consolidated" || sheetName === "consolidatedsheet";
}

function isEmployeeSummarySheet() {
  return isManningSheet() || isManningCrossTrainingSheet() ||
    isManningAttendanceRelieverSheet() || isMasterlistDashboard() ||
    isConsolidatedSheet();
}

function isTardinessSummaryDashboard() {
  return ["dashboard 2", "dashboard 3"].includes(
    dashboardKey(state.activeDashboard),
  );
}

function isIdrSheet() {
  return dashboardKey(state.activeDashboard).replace(/\s/g, "") ===
      "dashboard5" &&
    normalizeHeader(state.sheetName) === "idr";
}

function isAbsentMonitoringDashboard() {
  return dashboardKey(state.activeDashboard) === "dashboard 3";
}

function getMonitoringLabel() {
  return isAbsentMonitoringDashboard() ? "Absent" : "Tardiness";
}

function normalizeHeader(header) {
  return String(header).toLowerCase().replace(/[^a-z0-9]/g, "");
}

function editableFieldName(header) {
  const field = normalizeHeader(header);
  return field === "postingnonposting" ? "posting" : field;
}

function getPlantillaDetailsCutoffIndex() {
  if (state.activeDashboard !== "manning") return -1;
  return state.headers.findIndex((header) =>
    normalizeHeader(header) === "completeaddress"
  );
}

function openDetailsDrawer(rowIndex) {
  const isTardinessSummary = isTardinessSummaryDashboard();
  const isIdr = isIdrSheet();
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  if (
    !isEmployeeSummarySheet() &&
    !isTardinessSummary &&
    !isIdr &&
    !isLeaveMonitoring
  ) return;
  const row = state.rows[rowIndex];
  if (!row) return;

  state.tardinessEditRowIndex = null;
  els.detailsEditActions.classList.add("hidden");
  els.cancelDetailsEditButton.classList.add("hidden");
  els.saveDetailsEditButton.classList.add("hidden");
  const masterlistColumns = isMasterlistDashboard() ? getMasterlistColumns() : [];
  const tardinessColumns = isTardinessSummary
    ? getTardinessSummaryColumns()
    : [];
  const idrColumns = isIdr ? getMappedColumns(IDR_TABLE_COLUMNS) : [];
  const fullNameIndex = isTardinessSummary
    ? tardinessColumns.find((column) => column.label === "FULL NAME")?.index ?? -1
    : isIdr
    ? idrColumns.find((column) => column.label === "FULL NAME")?.index ?? -1
    : masterlistColumns.find((column) => column.label === "FULL NAME")?.index
      ?? state.headers.findIndex((header) => normalizeHeader(header) === "fullname");
  const employeeCodeIndex = isTardinessSummary
    ? tardinessColumns.find((column) => column.label === "EMPCODE")?.index ?? -1
    : isIdr
    ? idrColumns.find((column) => column.label === "EMPLOC")?.index ?? -1
    : masterlistColumns.find((column) => column.label === "EMPCODE")?.index
      ?? state.headers.findIndex((header) => normalizeHeader(header) === "empcode");
  const fullName = fullNameIndex >= 0 && row[fullNameIndex] ? String(row[fullNameIndex]) : "";
  els.detailsTitle.textContent = fullName ||
    (isTardinessSummary
      ? `${getMonitoringLabel()} record`
      : isIdr
      ? "IDR record"
      : "Employee details");
  const initials = fullName.trim().split(/\s+/).filter(Boolean).slice(0, 2).map((part) => part.charAt(0).toUpperCase()).join("");
  els.detailsAvatar.textContent = initials || "?";
  document.querySelector("#detailsDrawer .eyebrow").textContent = isIdr
    ? "Incident record"
    : isLeaveMonitoring
    ? "Leave record"
    : "Employee record";
  els.detailsSubtitle.textContent = employeeCodeIndex >= 0 && row[employeeCodeIndex]
    ? `${isIdr ? "EMPLOC" : "Employee code"}: ${row[employeeCodeIndex]}`
    : "";
  document.querySelector("#detailsSectionTitle").textContent = isMasterlistDashboard()
    ? "View details"
    : isTardinessSummary
    ? `${getMonitoringLabel()} details`
    : isIdr
    ? "Incident details"
    : isLeaveMonitoring
    ? "Leave details"
    : "Personal details";
  els.detailsFields.innerHTML = "";

  const hiddenColumns = isMasterlistDashboard()
    ? new Set(MASTERLIST_SUMMARY_COLUMNS.flatMap(({ aliases }) => aliases.map(normalizeHeader)))
    : isTardinessSummary
    ? new Set(TARDINESS_SUMMARY_COLUMNS.flatMap(({ aliases }) => aliases.map(normalizeHeader)))
    : isIdr
    ? new Set(IDR_TABLE_COLUMNS.flatMap(({ aliases }) =>
      aliases.map(normalizeHeader)
    ))
    : isLeaveMonitoring
    ? new Set([
      "no",
      "empcode",
      "fullname",
      "sectionbldg",
      "position",
      "leavetype",
      "relieverby",
      "leavestart",
      "status",
    ])
    : new Set(["empcode", "fullname", "lastday", "transferstatus"]);
  const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
  const detailsCutoffIndex = getPlantillaDetailsCutoffIndex();
  state.headers.forEach((header, index) => {
    if (detailsCutoffIndex >= 0 && index > detailsCutoffIndex) return;
    const normalizedHeader = normalizeHeader(header);
    if (hiddenColumns.has(normalizedHeader) || /^no\d*$/.test(normalizedHeader) || String(header).trim() === "%") return;
    const item = document.createElement("div");
    item.className = "detail-item";
    const label = document.createElement("dt");
    label.textContent = formatDetailLabel(header || `Column ${index + 1}`);
    const value = document.createElement("dd");
    value.textContent = (
      isManningCrossTrainingSheet() &&
          ["areaassignmentsection", "position"].includes(normalizedHeader)
        ? getDisplayedCrossTrainingFieldValue(row, index, normalizedHeader)
        : formatDashboardCell(row[index], rawRow[index], header)
    ).trim() || "—";
    item.append(label, value);
    els.detailsFields.appendChild(item);
  });

  if (!els.detailsFields.children.length) {
    const emptyMessage = document.createElement("p");
    emptyMessage.className = "drawer-empty";
    emptyMessage.textContent = "There are no additional fields for this employee.";
    els.detailsFields.appendChild(emptyMessage);
  }
  els.detailsDrawer.showModal();
}

function getTardinessLateRange(label) {
  const match = /(?:^|\D)([0-6])(?=\D|$)/.exec(String(label ?? ""));
  return match ? TARDINESS_LATE_RANGES[match[1]] : "";
}

function openTardinessEditDrawer(rowIndex) {
  if (!isTardinessSummaryDashboard()) return;
  const monitoringLabel = getMonitoringLabel();
  const row = state.rows[rowIndex];
  if (!row) return;

  const editColumns = TARDINESS_EDITABLE_FIELDS.map((field) => ({
    ...field,
    index: getTardinessColumnIndex(field.aliases),
  }));
  const missingColumns = editColumns
    .filter((field) => field.index < 0)
    .map((field) => field.label);
  const employeeCodeIndex = getTardinessColumnIndex([
    "EMPCODE",
    "EMPLOYEE CODE",
    "EMP CODE",
  ]);
  const fullNameIndex = getTardinessColumnIndex([
    "FULLNAME",
    "FULL NAME",
    "EMPLOYEE NAME",
    "NAME",
  ]);
  if (employeeCodeIndex < 0) missingColumns.push("EMPCODE");
  if (getTardinessColumnIndex(["LATE RANGE"]) < 0) {
    missingColumns.push("LATE RANGE");
  }
  if (missingColumns.length) {
    toast(`Cannot edit this row. Missing or duplicate columns: ${missingColumns.join(", ")}.`);
    return;
  }

  const employeeCode = String(row[employeeCodeIndex] ?? "").trim();
  const rowNumber = state.rowNumbers[rowIndex];
  if (!employeeCode || !Number.isInteger(rowNumber)) {
    toast(`This ${monitoringLabel.toLowerCase()} row is missing a valid EMPCODE or row number. Refresh and try again.`);
    return;
  }

  const fullName = fullNameIndex >= 0
    ? String(row[fullNameIndex] ?? "").trim()
    : "";
  state.tardinessEditRowIndex = rowIndex;
  els.cancelDetailsEditButton.classList.remove("hidden");
  els.saveDetailsEditButton.classList.remove("hidden");
  els.detailsTitle.textContent = fullName || `${monitoringLabel} record`;
  els.detailsAvatar.textContent = fullName
    .split(/\s+/)
    .filter(Boolean)
    .slice(0, 2)
    .map((part) => part.charAt(0).toUpperCase())
    .join("") || "?";
  els.detailsSubtitle.textContent = `Employee code: ${employeeCode}`;
  document.querySelector("#detailsSectionTitle").textContent =
    `Edit ${monitoringLabel.toLowerCase()} details`;
  els.detailsFields.replaceChildren();

  let labelInput = null;
  editColumns.forEach(({ field, label, index, options }) => {
    const item = document.createElement("div");
    item.className = "detail-item";
    const term = document.createElement("dt");
    term.textContent = label;
    const description = document.createElement("dd");
    const input = document.createElement(options ? "select" : "input");
    input.className = "detail-edit-input";
    const originalValue = String(row[index] ?? "").toUpperCase();
    if (options) {
      options.forEach(({ value, label: optionLabel, disabled }) => {
        const option = document.createElement("option");
        option.value = value;
        option.textContent = optionLabel;
        option.disabled = Boolean(disabled);
        input.appendChild(option);
      });
      input.value = originalValue;
    } else {
      input.type = "text";
      input.maxLength = 5000;
      input.autocomplete = "off";
      input.value = originalValue;
      input.addEventListener("input", () => {
        input.value = input.value.toUpperCase();
      });
    }
    input.dataset.tardinessField = field;
    input.dataset.originalValue = originalValue;
    if (field === "label") labelInput = input;
    description.appendChild(input instanceof HTMLSelectElement
      ? addDropdownOptionEditor(input, field, label)
      : input);
    item.append(term, description);
    els.detailsFields.appendChild(item);
  });

  const rangeItem = document.createElement("div");
  rangeItem.className = "detail-item";
  const rangeTerm = document.createElement("dt");
  rangeTerm.textContent = "LATE RANGE (AUTO)";
  const rangeDescription = document.createElement("dd");
  const rangeInput = document.createElement("input");
  rangeInput.className = "detail-edit-input";
  rangeInput.type = "text";
  rangeInput.readOnly = true;
  rangeInput.setAttribute("aria-label", "Calculated late range");
  const updateLateRangePreview = () => {
    rangeInput.value = getTardinessLateRange(labelInput?.value || "") || "—";
  };
  updateLateRangePreview();
  labelInput?.addEventListener("input", updateLateRangePreview);
  rangeDescription.appendChild(rangeInput);
  rangeItem.append(rangeTerm, rangeDescription);
  els.detailsFields.appendChild(rangeItem);

  els.detailsEditActions.classList.remove("hidden");
  els.saveDetailsEditButton.disabled = false;
  els.saveDetailsEditButton.textContent = "Save changes";
  els.detailsDrawer.showModal();
}

async function saveTardinessRow() {
  if (state.savingTardinessRow) return;
  const monitoringLabel = getMonitoringLabel();
  const rowIndex = state.tardinessEditRowIndex;
  const row = Number.isInteger(rowIndex) ? state.rows[rowIndex] : null;
  const employeeCodeIndex = getTardinessColumnIndex([
    "EMPCODE",
    "EMPLOYEE CODE",
    "EMP CODE",
  ]);
  const employeeCode = row && employeeCodeIndex >= 0
    ? String(row[employeeCodeIndex] ?? "").trim()
    : "";
  const rowNumber = Number.isInteger(rowIndex)
    ? state.rowNumbers[rowIndex]
    : null;
  if (!row || !employeeCode || !Number.isInteger(rowNumber)) {
    toast(`The selected ${monitoringLabel.toLowerCase()} row is no longer available. Refresh and try again.`);
    return;
  }

  const changes = Array.from(
    els.detailsFields.querySelectorAll("[data-tardiness-field]"),
  ).flatMap((input) => {
    const value = input.value.toUpperCase();
    return value !== input.dataset.originalValue
      ? [{ field: input.dataset.tardinessField, value }]
      : [];
  });
  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const dataLoadId = state.dataLoadId;
  state.savingTardinessRow = true;
  els.saveDetailsEditButton.disabled = true;
  els.saveDetailsEditButton.textContent = "Saving...";
  try {
    const result = await api("tardinessRowUpdate", {
      sheetName,
      rowNumber,
      empCode: employeeCode,
      changes,
    });
    if (result?.unchanged) {
      els.detailsDrawer.close();
      toast("No changes to save.");
      return;
    }
    if (
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      state.dataLoadId !== dataLoadId
    ) {
      els.detailsDrawer.close();
      toast(`${monitoringLabel} row saved.`);
      return;
    }
    const refreshed = await loadSheetData(dataLoadId);
    els.detailsDrawer.close();
    toast(refreshed
      ? `${monitoringLabel} row updated.`
      : `${monitoringLabel} row saved, but the table could not refresh. Use Refresh to reload it.`);
  } catch (error) {
    toast(error.message || `Could not save this ${monitoringLabel.toLowerCase()} row.`);
  } finally {
    state.savingTardinessRow = false;
    els.saveDetailsEditButton.disabled = false;
    els.saveDetailsEditButton.textContent = "Save changes";
    applyPendingAppUpdate();
  }
}

function formatDetailLabel(header) {
  return String(header).toLowerCase().replace(/(^|[\s/(-])([a-z])/g, (match, prefix, letter) => `${prefix}${letter.toUpperCase()}`);
}

function toast(message) {
  showNoticeModal(message);
}

function showNoticeModal(message, title = "Notification", onClose) {
  els.noticeTitle.textContent = title;
  els.noticeMessage.textContent = message;
  if (onClose) els.noticeDialog.addEventListener("close", onClose, { once: true });
  if (!els.noticeDialog.open) els.noticeDialog.showModal();
}

function confirmModal(message) {
  if (els.confirmDialog.open) return Promise.resolve(false);
  els.confirmMessage.textContent = message;
  els.confirmDialog.returnValue = "";
  return new Promise((resolve) => {
    els.confirmDialog.addEventListener("close", () => {
      resolve(els.confirmDialog.returnValue === "confirm");
    }, { once: true });
    els.confirmDialog.showModal();
  });
}
