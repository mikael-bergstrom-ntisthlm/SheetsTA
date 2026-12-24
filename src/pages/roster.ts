import { LibGClassroom } from "../libs/classroom.js";
import { LibConfig } from "../libs/config.js";
import { LibGSheets } from "../libs/sheets.js";
import { LibStudents } from "../libs/students.js";
import { LibUtils } from "../libs/utils.js";

//TODO: Get students from the roster (to, for instance, the overview)

export namespace PageRoster {

  const rosterSheetName = "_ROSTER";

  export const studentDataColumnSetup: LibStudents.StudentDataColumnSetup = {
    courseName: { title: "Classroom", num: 1 },
    courseId: { title: "CourseID", num: 2 },
    name: { title: "Name", num: 3 },
    surname: { title: "Surname", num: 4 },
    email: { title: "Email", num: 5 },
    id: { title: "UserID", num: 6 }
  }

  /**
   * Add or update a sheet with roster information of one or more classrooms as defined in a config
   * @param {LibConfig.Config} config - The config to get roster info from
   * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet - The spreadsheet document to add roster sheet to
   */
  export function Update(config: LibConfig.Config, spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet) {

    const rosterSheet = LibGSheets.CreateOrGetSheet(rosterSheetName, spreadsheet, true);
    if (!rosterSheet) return;

    const roster = LibGClassroom.GetRoster(config);
    const rosterValues = LibUtils.ObjectArrayToValueArray<LibStudents.StudentData, LibStudents.StudentDataColumnSetup>(
      roster, studentDataColumnSetup
    )

    LibGSheets.InsertValuesAt(rosterValues, rosterSheet.getRange(1, 1));
  }
}