import { LibGClassroom } from "../libs/classroom.js";
import { LibConfig } from "../libs/config.js"
import { LibGSheets } from "../libs/sheets.js"
import { LibStudents } from "../libs/students.js";
import { LibUtils } from "../libs/utils.js";


export namespace PageGitOverview {

  const _DefaultGitOverviewSheetName = "GITHUB"

  const _gitOverviewColumnSetup: GitOverviewRowColumnSetup = {
    courseName: { title: "Course", num: 1 },
    assignmentName: { title: "Assignment", num: 2 },
    fullName: { title: "Name", num: 3 },
    gitUrls: {title: "Urls", num: 4}
  };


  export function Update(config: LibConfig.Config, spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet) {

    const gitOverviewOrigo = LibGSheets.CreateOrGetSheet(
      _DefaultGitOverviewSheetName,
      spreadsheet, true
    ).getRange(1, 1);

    const configs: Map<string, LibConfig.Config> = LibConfig.ConfigSplitByTargetSheet(config);
    const rows: GitOverviewRow[] = [];

    configs.forEach((config, targetSheetName) => {

      const roster = LibGClassroom.GetRoster(config);
      const studentSubmissions = LibGClassroom.GetStudentSubmissions(config);

      roster.forEach(student => {
        const matchingSubmissions = LibStudents.GetMatchingSubmissions(
          student,
          studentSubmissions,
          LibGClassroom.FilterProfileGithub
        );

        // Skip students with no submissions
        if (matchingSubmissions.length === 0) return;

        rows.push({
          courseName: student.courseName,
          assignmentName: targetSheetName,
          fullName: student.surname + " " + student.name,
          gitUrls: matchingSubmissions
        });
      })
    })

    // Generate 2d array
    const values = LibUtils.ObjectArrayToValueArray<GitOverviewRow, GitOverviewRowColumnSetup>(
      rows, _gitOverviewColumnSetup
    )

    LibGSheets.InsertValuesAt(values, gitOverviewOrigo);
  }

  interface GitOverviewRow {
    courseName: string,
    assignmentName: string,
    fullName: string,
    gitUrls: string
  }

  interface GitOverviewRowColumnSetup {
    courseName: LibUtils.ColumnMetadata,
    assignmentName: LibUtils.ColumnMetadata,
    fullName: LibUtils.ColumnMetadata,
    gitUrls: LibUtils.ColumnMetadata
  }

}