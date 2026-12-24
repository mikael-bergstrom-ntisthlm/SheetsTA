/// <reference types="google-apps-script" />

import { LibGClassroom } from "./libs/classroom.js";
import { LibConfig } from "./libs/config.js";
import { LibGSheets } from "./libs/sheets.js";
import { LibGDocs } from "./libs/docs.js";
import { LibUtils } from "./libs/utils.js";
import { LibGithub } from "./libs/github.js";
import { PageMasterConfig } from "./pages/masterconfig.js";
import { PageRoster } from "./pages/roster.js";
import { PageSubmissions } from "./pages/submissions.js";
import { PageStudentGrading } from "./pages/studentgrading.js";
import { PageGradingOverview } from "./pages/gradingoverview.js";
import { PageRubrics } from "./pages/rubrics.js";
import { PageResponse } from "./pages/response.js";
import { PageStudentDetails } from "./pages/studentdetails.js";

function Setup() {
  let ui = SpreadsheetApp.getUi();
  const prefix: string = "SheetsTA2.";

  // TODO: Restructure menus

  /**
   * - Tools
   *   - Get list of classrooms
   *   - Selected course ID
   *     - Get roster
   *     - Get list of assignments
   *     - Get submissions
   *   - Activity tracking
   *     - Get document activity (weeks)
   *     - Get document activity (dates)
   *     - ----
   *     - Get github repo activity (weeks)
   *     - Get github repo activity (dates)
   *   - Sanitize Github URLs
   * - Setup
   *   - Create config sheet
   *   - ----
   *   - Import rubrics sheet
   *   - Create/update grading overview sheet
   *   - Create/update single student grading sheet
   *   - Create/update response document template
   *   - ---- (Note: all ↓ should be as non-destructive as possible. Guardrails!)
   *   - Overview: update rubrics
   *   - Overview: update which criteria are active
   *   - Overview: update roster
   * - Grading
   *   - Update submissions
   *   - Grading: transfer to overview
   *   - Grading: transfer from overview
   *   - Response: Create/update student response
   *   - Response: Read data from response doc
   * - Response
   */

  ui.createMenu("SheetsTA2")
    .addSubMenu(
      SpreadsheetApp.getUi().createMenu("Tools")
        .addItem("Get list of active classrooms", `${prefix}GetClassrooms`)
        .addSubMenu(
          SpreadsheetApp.getUi().createMenu("Selected course ID")
            .addItem("Get roster from Classroom", `${prefix}GetRoster`)
            .addItem("Get list of assignments", `${prefix}GetAssignments`)
            .addItem("Get student submissions", `${prefix}GetStudentSubmissions`)
        )
        .addSubMenu(
          SpreadsheetApp.getUi().createMenu("Activity tracking")
            .addItem("Get document activity (weeks)", `${prefix}GetDocActivityWeeks`)
            .addItem("Get document activity (dates)", `${prefix}GetDocActivityDates`)
            .addSeparator()
            .addItem("Get github repo activity (weeks)", `${prefix}GetGithubRepoActivityWeeks`)
            .addItem("Get github repo activity (dates)", `${prefix}GetGithubRepoActivityDates`)
        )
        .addItem("Sanitize Github URLs", "SheetsTA2.SanitizeGithubURLs")
    )
    .addSubMenu(
      SpreadsheetApp.getUi().createMenu("Setup")
        .addItem("Create master config", `${prefix}MasterConfigCreate`)
        .addSeparator()
        .addItem("Update roster page", `${prefix}UpdateRoster`)
        .addItem("Update submissions page", `${prefix}UpdateSubmissions`)
        .addSeparator()
        .addItem("Setup grading overview sheet", `${prefix}SetupGradingOverviewSheet`)
        .addItem("Setup student grading sheet", `${prefix}SetupStudentGradingSheet`)
        .addItem("Setup response document template", `${prefix}SetupResponseTemplate`)
        .addSeparator()
        .addItem("Add roster to grading overview sheet", `${prefix}AddRosterToOverviewSheet`)
        .addItem("Update active criteria in overview sheet", `${prefix}UpdateGradingOverviewActiveFromTemplate`)
        .addSeparator()
        .addItem("Add column of unfiltered student submissions", `${prefix}AddSubmissionColumns`)
        .addItem("Add column of filtered student submissions (github links)", `${prefix}AddSubmissionColumnsGit`)
        .addItem("Add column of filtered student submissions (videos)", `${prefix}AddSubmissionColumnsVideo`)
        .addItem("Add column of filtered student submissions (images)", `${prefix}AddSubmissionColumnsImage`)
    )
    .addSeparator()
    .addItem("Student grading: Clear", `${prefix}ClearStudentGradingSheet`)
    .addSeparator()
    .addItem("Student grade: Transfer to grading overview & clear", `${prefix}TransferFromStudentGradingToOverview`)
    .addItem("Student grade: Transfer from master grading sheet", `${prefix}TransferFromOverviewToStudentGrading`)
    .addSeparator()
    .addItem("Generate/Update response for student", `${prefix}GenerateResponseDocForStudent`)
    .addItem("Read data back from selected student's response sheet", `${prefix}ReadStudentDataFromResponseDoc`)
    .addToUi();
  Logger.log("Inited");
}

/* -----------------------------------------------------------------------------
  DIRECT MANIPULATION
------------------------------------------------------------------------------*/
//#region Direct manipulation

function GetClassrooms() {
  const classroomsOrigo = SpreadsheetApp
    .getActiveSheet()
    .getActiveRange();
  if (!classroomsOrigo) return;

  const values = LibGClassroom.GetClassrooms();
  LibGSheets.InsertValuesAt(values, classroomsOrigo);
}

function GetRoster() {

  let range = SpreadsheetApp.getActiveSheet().getActiveRange();
  if (!range) return;

  const config = LibConfig.GetFromRange(range);
  if (!config) return;

  let rosterOrigo = range.offset(range.getHeight(), 0, 1, 1);

  const values = LibGClassroom.GetRoster(config);
  LibGSheets.InsertValuesAt(values, rosterOrigo);
}

function GetAssignments() {
  const range = SpreadsheetApp.getActiveSheet().getActiveRange();
  if (!range) return;

  let config = LibConfig.GetFromRange(range);
  if (!config) return;

  let assignmentsSheetOrigo = range.offset(range.getHeight(), 0, 1, 1);

  const assignments = LibGClassroom.GetAssignments(config);

  let map: LibGClassroom.AssignmentColumnSetup = {
    title: { title: "Title", num: 1 },
    courseID: { title: "Course ID", num: 2 },
    courseworkID: { title: "Coursework ID", num: 3 }
  }

  // Map values to a 2d-array, using a predefined column map
  const values = LibUtils.MapColumns<LibGClassroom.Assignment, LibGClassroom.AssignmentColumnSetup>(assignments, map);

  LibGSheets.InsertValuesAt(
    values,
    assignmentsSheetOrigo);
}

function GetStudentSubmissions() {

  const range = SpreadsheetApp.getActiveSheet().getActiveRange();
  if (!range) return;

  let config = LibConfig.GetFromRange(range);
  if (!config) return;

  if (config.pairs.length < 1 || config.pairs[0].courseID == "" || config.pairs[0].courseworkID == "") {
    SpreadsheetApp.getUi().alert("Expected one or more course/assignment pair in selected cell");
    return;
  }

  let submissionsSheetOrigo = range.offset(range.getHeight(), 0, 1, 1);
  const submissions = LibGClassroom.GetStudentSubmissions(config);

  let map: LibGClassroom.SubmissionColumnSetup = {
    userID: { title: "User ID", num: 1 },
    courseID: { title: "Course ID", num: 2 },
    courseworkID: { title: "Coursework ID", num: 3 },
    state: { title: "State", num: 4 },
    type: { title: "Type", num: 5 },
    mime: { title: "MIME", num: 6 },
    url: { title: "URL", num: 7 },
  }

  const values = LibUtils.MapColumns<LibGClassroom.Submission, LibGClassroom.SubmissionColumnSetup>(submissions, map);

  LibGSheets.InsertValuesAt(values, submissionsSheetOrigo);
}

//#endregion

/* -----------------------------------------------------------------------------
  ACTIVITY TRACKING
------------------------------------------------------------------------------*/
//#region Activity tracking

function GetDocActivityWeeks() {
  LibGSheets.ProcessCurrentRange(row => GetDocActivity(row, "w"));
}

function GetDocActivityDates() {
  LibGSheets.ProcessCurrentRange(row => GetDocActivity(row, "yyyy-MM-dd"));
}

function GetGithubRepoActivityDates() {
  LibGSheets.ProcessCurrentRange(row => GetGithubRepoActivity(row, "yyyy-MM-dd"));
}

function GetGithubRepoActivityWeeks() {
  LibGSheets.ProcessCurrentRange(row => GetGithubRepoActivity(row, "w"));
}

function GetDocActivity(row: any[], format: string) {

  const dates = LibGDocs.GetEditDates(
    String(row[0]), // DocURL
    row.length > 1 ? String(row[1]) : undefined // User ID
  );

  return LibUtils.GetUniqueDateStrings(dates, format);
}

function GetGithubRepoActivity(row: any[], format: string): string[] {
  const repo = LibGithub.InterpretURL(String(row[0]))
  if (repo == undefined) return []

  const dates = LibGithub.GetCommitDates(
    repo,
    row.length > 1 ? String(row[1]) : undefined
  );

  return LibUtils.GetUniqueDateStrings(dates, format);
}

//#endregion

/* -----------------------------------------------------------------------------
  MASTER CONFIG
------------------------------------------------------------------------------*/
//#region Master config

function MasterConfigCreate() {
  PageMasterConfig.CreateOrUpdateSetupSheet(SpreadsheetApp.getActive());
}

function UpdateRoster() {
  const spreadsheet = SpreadsheetApp.getActive();
  const config = PageMasterConfig.GetMasterConfig(spreadsheet)
  if (!config || !spreadsheet) return;
  PageRoster.Update(config, spreadsheet);
}

function UpdateSubmissions() {
  const spreadsheet = SpreadsheetApp.getActive();
  const config = PageMasterConfig.GetMasterConfig(spreadsheet)
  if (!config || !spreadsheet) return;
  PageSubmissions.Update(config, spreadsheet);
}

function UpdateAll() {
  const spreadsheet = SpreadsheetApp.getActive();
  const config = PageMasterConfig.GetMasterConfig(spreadsheet)
  if (!config || !spreadsheet) return;
  PageMasterConfig.UpdateAllPages(config, spreadsheet);
}

//#endregion

/* -----------------------------------------------------------------------------
  GRADING SHEETS
------------------------------------------------------------------------------*/
//#region Grading sheets

function SetupGradingOverviewSheet() {
  const spreadsheet = SpreadsheetApp.getActive();
  const config = PageMasterConfig.GetMasterConfig(spreadsheet)
  if (!config || !spreadsheet) {
    Browser.msgBox("Missing config sheet failed to get spreadsheet");
    return;
  }

  PageGradingOverview.Setup.Setup(spreadsheet, config);
}

function AddRosterToOverviewSheet() {
  const spreadsheet = SpreadsheetApp.getActive();
  const gradingOverviewSheet = PageGradingOverview.GetDefaultGradingOverviewSheet(spreadsheet);
  const config = PageMasterConfig.GetMasterConfig(spreadsheet)
  if (!config || !gradingOverviewSheet) {
    Browser.msgBox("Missing config sheet or grading overview sheet");
    return;
  }

  PageGradingOverview.AddRoster(config, gradingOverviewSheet);
}

function UpdateGradingOverviewActiveFromTemplate() {
  const spreadsheet = SpreadsheetApp.getActive();
  PageGradingOverview.Setup.UpdateActiveCriteriaFromTemplate(spreadsheet)
}

function SetupStudentGradingSheet() {
  PageStudentGrading.Setup.Setup(SpreadsheetApp.getActive());
}

function ClearStudentGradingSheet() {
  const studentGradingSheet = PageStudentGrading.GetDefaultStudentGradingSheet(SpreadsheetApp.getActive());
  if (!studentGradingSheet) return;

  PageStudentGrading.ClearGrading(studentGradingSheet);
}

function TransferFromStudentGradingToOverview() {
  const spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet = SpreadsheetApp.getActive();
  const studentGradingSheet = PageStudentGrading.GetDefaultStudentGradingSheet(spreadsheet);
  const gradingOverviewSheet = PageGradingOverview.GetDefaultGradingOverviewSheet(spreadsheet);
  const rubricsSheet = PageRubrics.GetDefaultRubricsSheet(spreadsheet);
  if (!studentGradingSheet || !gradingOverviewSheet || !rubricsSheet) return;

  const userId = PageStudentGrading.GetSelectedUserId(studentGradingSheet);
  if (userId === "") return;

  const gradingData = PageStudentDetails.GetStudentGradingData(
    PageRubrics.GetRubrics(rubricsSheet),
    studentGradingSheet,
    PageStudentGrading.setup
  )

  PageGradingOverview.InsertRubricData(userId, gradingData, gradingOverviewSheet);
  PageStudentGrading.ClearGrading(studentGradingSheet);
}

function TransferFromOverviewToStudentGrading() {
  const spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet = SpreadsheetApp.getActive();
  const studentGradingSheet = PageStudentGrading.GetDefaultStudentGradingSheet(spreadsheet);
  const gradingOverviewSheet = PageGradingOverview.GetDefaultGradingOverviewSheet(spreadsheet);
  const rubricsSheet = PageRubrics.GetDefaultRubricsSheet(spreadsheet);
  if (!studentGradingSheet || !gradingOverviewSheet || !rubricsSheet) return;

  const userId = PageStudentGrading.GetSelectedUserId(studentGradingSheet);
  if (userId === "") return;

  let student = PageGradingOverview.GetStudentDataRubrics(
    userId,
    rubricsSheet,
    gradingOverviewSheet
  );
  if (!student) return;

  PageStudentDetails.InsertStudentDataRubrics(
    student,
    studentGradingSheet,
    PageStudentGrading.setup
  );
}

//#endregion

/* -----------------------------------------------------------------------------
  SUBMISSION COLUMNS
------------------------------------------------------------------------------*/
//#region Submission columns

function AddSubmissionColumns() {
  const spreadsheet = SpreadsheetApp.getActive();
  const gradingOverviewSheet = PageGradingOverview.GetDefaultGradingOverviewSheet(spreadsheet);
  const config = PageMasterConfig.GetMasterConfig(spreadsheet);
  if (!config || !gradingOverviewSheet) {
    Browser.msgBox("Missing config sheet or grading overview sheet");
    return;
  }

  const profile: LibGClassroom.SubmissionFilterProfile = {
    name: "all",
    mimeFilter: null,
    typeFilter: null,
    urlFilter: null
  }

  PageGradingOverview.AddSubmissionCategoryColumns(gradingOverviewSheet, config, profile);
}

function AddSubmissionColumnsGit() {
  const spreadsheet = SpreadsheetApp.getActive();
  const gradingOverviewSheet = PageGradingOverview.GetDefaultGradingOverviewSheet(spreadsheet);
  const config = PageMasterConfig.GetMasterConfig(spreadsheet);
  if (!config || !gradingOverviewSheet) {
    Browser.msgBox("Missing config sheet or grading overview sheet");
    return;
  }

  const profile: LibGClassroom.SubmissionFilterProfile = {
    name: "git",
    mimeFilter: null,
    typeFilter: null,
    urlFilter: /github\.com/
  }

  PageGradingOverview.AddSubmissionCategoryColumns(gradingOverviewSheet, config, profile);
}

function AddSubmissionColumnsVideo() {
  const spreadsheet = SpreadsheetApp.getActive();
  const gradingOverviewSheet = PageGradingOverview.GetDefaultGradingOverviewSheet(spreadsheet);
  const config = PageMasterConfig.GetMasterConfig(spreadsheet);
  if (!config || !gradingOverviewSheet) {
    Browser.msgBox("Missing config sheet or grading overview sheet");
    return;
  }

  const profile: LibGClassroom.SubmissionFilterProfile = {
    name: "video",
    mimeFilter: /video/,
    typeFilter: null,
    urlFilter: null
  }

  PageGradingOverview.AddSubmissionCategoryColumns(gradingOverviewSheet, config, profile);
}

function AddSubmissionColumnsImage() {
  const spreadsheet = SpreadsheetApp.getActive();
  const gradingOverviewSheet = PageGradingOverview.GetDefaultGradingOverviewSheet(spreadsheet);
  const config = PageMasterConfig.GetMasterConfig(spreadsheet);
  if (!config || !gradingOverviewSheet) {
    Browser.msgBox("Missing config sheet or grading overview sheet");
    return;
  }

  const profile: LibGClassroom.SubmissionFilterProfile = {
    name: "image",
    mimeFilter: /image/,
    typeFilter: null,
    urlFilter: null
  }

  PageGradingOverview.AddSubmissionCategoryColumns(gradingOverviewSheet, config, profile);
}

//#endregion

/* -----------------------------------------------------------------------------
  RESPONSE DOCS
------------------------------------------------------------------------------*/
//#region Response docs

function SetupResponseTemplate() {
  PageResponse.Setup(SpreadsheetApp.getActive());
}

function GenerateResponseDocForStudent() {
  const spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet = SpreadsheetApp.getActive();
  const gradingOverviewSheet = PageGradingOverview.GetDefaultGradingOverviewSheet(spreadsheet);
  const rubricsSheet = PageRubrics.GetDefaultRubricsSheet(spreadsheet);
  const responseTemplateSheet = PageResponse.GetDefaultResponseTemplateSheet(spreadsheet)
  if (!gradingOverviewSheet || !rubricsSheet || !responseTemplateSheet) return;

  const rowBlocks = LibGSheets.GetFullWidthBlocksOfSelection(gradingOverviewSheet);

  const targetFolder = DriveApp.getFileById(spreadsheet.getId()).getParents().next();

  const tagColNumbers = PageGradingOverview.MakeTagColNumberMap(gradingOverviewSheet);

  const assignmentName = PageGradingOverview.GetAssignmentName(gradingOverviewSheet);

  PageResponse.GenerateOrUpdateResponseDocuments(
    rowBlocks,
    tagColNumbers,
    PageGradingOverview.studentColumnSetup,
    targetFolder,
    responseTemplateSheet,
    rubricsSheet,
    assignmentName
  )

}

function ReadStudentDataFromResponseDoc() {

  const spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet = SpreadsheetApp.getActive();
  const gradingOverviewSheet = PageGradingOverview.GetDefaultGradingOverviewSheet(spreadsheet);
  const rubricsSheet = PageRubrics.GetDefaultRubricsSheet(spreadsheet);
  if (!gradingOverviewSheet || !rubricsSheet) return;

  const rowBlocks = LibGSheets.GetFullWidthBlocksOfSelection(gradingOverviewSheet);

  const tagColNumbers = PageGradingOverview.MakeTagColNumberMap(gradingOverviewSheet);

  PageResponse.ReadDataBackFromResponseDocs(
    rowBlocks,
    tagColNumbers,
    rubricsSheet
  )
}

//#endregion

/* -----------------------------------------------------------------------------
  UTILS
------------------------------------------------------------------------------*/
//#region Utilities

function SanitizeGithubURLs() {
  let range = SpreadsheetApp.getActiveSheet().getActiveRange();
  if (range == undefined) return;
  let values = range.getValues();

  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      values[r][c] = LibGithub.UrlSanitize(values[r][c])
    }
  }
  range.setValues(values);
}

//#endregion

// REFERENCES
//  https://github.com/tomoyanakano/clasp-typescript-template