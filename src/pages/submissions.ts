import { LibGClassroom } from "../libs/classroom.js";
import { LibConfig } from "../libs/config.js";
import { LibGSheets } from "../libs/sheets.js";
import { LibUtils } from "../libs/utils.js";

export namespace PageSubmissions {

  const _SubmissionsSheetDefaultName = "SUBMISSIONS";

  const _submissionsColumnSetup: LibGClassroom.SubmissionColumnSetup = {
    userID: {title: "User ID", num: 1},
    courseID: {title: "Course ID", num: 2},
    courseworkID: {title: "Coursework ID", num: 3},
    state: {title: "State", num: 4},
    type: {title: "Type", num: 5},
    mime: {title: "MIME", num: 6},
    url: {title: "URL", num: 7},
  }

  /**
   * Add or update a sheet of student submissions to course assignments as defined in a config
   * @param {LibConfig.Config} config - The config to get course/assignment info from
   * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet - The spreadsheet document to add/update submissions to
   */
  export function Update(config: LibConfig.Config, spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet) {

    // Make one config per target sheet
    const configs: Map<string, LibConfig.Config> = LibConfig.ConfigSplitByTargetSheet(config);

    configs.forEach((config, targetSheet) => {

      // Get student submissions
      const submissions = LibGClassroom.GetStudentSubmissions(config);
      const submissionsOrigo = LibGSheets.CreateOrGetSheet(targetSheet, spreadsheet, true).getRange(1, 1);

      const values = LibUtils.MapColumns<LibGClassroom.Submission, LibGClassroom.SubmissionColumnSetup>(submissions, _submissionsColumnSetup);

      // Insert submissions
      LibGSheets.InsertValuesAt(values, submissionsOrigo);
    });
  }
}