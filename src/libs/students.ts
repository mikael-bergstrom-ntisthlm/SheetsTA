import { LibGClassroom } from "./classroom.js";
import { LibRubrics } from "./rubrics.js";
import { LibUtils } from "./utils.js";

export namespace LibStudents {

  export const PrototypeStudentData: StudentData = {
    name: "", id: "", courseName: "", courseId: "", surname: "", email: ""
  }

  /**
   * Takes a set of row-data and inserts it into a Student object, using a tag
   * map to determine which of the row's columns maps to which criterion
   * The student needs to already have rubrics! And the row-data needs to be full-width
   * @param student {LibStudents.StudentData}
   * @param tagColNumbers {Map<string, number>}
   * @param studentDataValues {string[]}
    */
  export function InsertRowDataIntoStudent(
    student: LibStudents.StudentData,
    tagColNumbers: Map<string, number>,
    studentDataValues: string[]
  ): void {

    if (student.gradingData === undefined) {
      return;
    }

    // Go through the rubrics
    student.gradingData.rubrics.forEach(rubric => {
      rubric.criteria.forEach(criterion => {

        // Find the column with a matching tag
        const colNumber = tagColNumbers.get(criterion.tag);
        if (colNumber === undefined) {
          Browser.msgBox(`No column found for criterion '${criterion.name}'`);
          return;
        }

        criterion.studentPassed =
          studentDataValues[colNumber] == "✔";
      });

      // Find column of rubric's overall grade
      const gradeCol = tagColNumbers.get(rubric.gradeTag);
      if (gradeCol === undefined) {
        Browser.msgBox(`No grade column found for rubric "${rubric.name}"`);
      } else {
        // Save rubric grade
        rubric.studentGrade = studentDataValues[gradeCol];
      }
    });

    // Get comment
    const colNumber = tagColNumbers.get("comment");
    if (colNumber === undefined) {
      Browser.msgBox("No column found for comment");
    }
    else {
      student.gradingData.comment = studentDataValues[colNumber];
    }
  }

  export function GetMatchingSubmissions(student: StudentData, studentSubmissions: LibGClassroom.Submission[], filterCategory: LibGClassroom.SubmissionFilterProfile) {
    const matchingSubmissions = studentSubmissions.filter(submission => {
      if (submission.userID != student.id) return false;
      if (filterCategory.mimeFilter && !filterCategory.mimeFilter.test(submission.mime)) return false;
      if (filterCategory.typeFilter && !filterCategory.typeFilter.test(submission.type)) return false;
      if (filterCategory.urlFilter && !filterCategory.urlFilter.test(submission.url)) return false;
      return true;
    })

    // If there are multiple submissions matching; join their URLs with commas
    return matchingSubmissions.map(submission => submission.url).join(',');
  }

  /* -----------------------------------------------------------------------------
    INTERFACES
  ------------------------------------------------------------------------------*/
  //#region Interfaces

  export interface StudentData {
    courseName: string,
    courseId: string,
    id: string,
    name: string,
    surname: string,
    email: string,
    gradingData?: GradingData,
  }

  export interface StudentDataColumnSetup {
    courseName: LibUtils.ColumnMetadata,
    courseId: LibUtils.ColumnMetadata,
    id: LibUtils.ColumnMetadata,
    name: LibUtils.ColumnMetadata,
    surname: LibUtils.ColumnMetadata,
    email: LibUtils.ColumnMetadata,
  }

  export interface GradingData {
    rubrics: LibRubrics.Rubric[],
    comment: string
  }

  // #endregion
}