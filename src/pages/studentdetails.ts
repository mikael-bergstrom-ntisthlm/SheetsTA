import { LibRubrics } from "../libs/rubrics.js";
import { LibGSheets } from "../libs/sheets.js";
import { LibStudents } from "../libs/students.js";
import { LibUtils } from "../libs/utils.js";

/**
 * *Student details* is a catchall for pages that present an individual student's
 * data, with rubrics as vertically-stacked blocks.
 */
export namespace PageStudentDetails {

  const _EditBoxColor: string = "#D9EAD3";

  /* ---------------------------------------------------------------------------
    SETUP
  ----------------------------------------------------------------------------*/
  //#region Setup

  /**
   * Setup a Student Details header block in a specified Sheet.
   * @param targetSheet The Sheet to add the block to
   * @param students The students whose names and IDs to use as dropdown options for the Name header field. Use an empty [] to skip adding a dropdown.
   * @param setup The setup config to use for things like what goes into what row/column
   */
  export function SetupHeaderBlock(
    targetSheet: GoogleAppsScript.Spreadsheet.Sheet,
    students: LibStudents.StudentData[],
    setup: StudentDetailsSetup
  ) {

    // -- PREP
    const studentNameIds: string[] = students
      .map(student => student.name + " " + student.surname + " | " + student.id);

    // Header rows
    const headerRange = targetSheet.getRange(1, 1, setup.RowHeaderHeight, GetHighestColumnNumber(setup));
    const headerValues = headerRange.getValues();

    // Setup student name cells
    if (setup.RowHeaderName > 0) {

      headerValues[setup.RowHeaderName - 1][setup.ColHeaderTitle - 1] = "Student name:";
      targetSheet.getRange(
        setup.RowHeaderName, setup.ColHeaderData,
        1, 4).merge();

      if (studentNameIds.length > 0) {
        let rule = SpreadsheetApp.newDataValidation().requireValueInList(studentNameIds).build();
        targetSheet.getRange(setup.RowHeaderName, setup.ColHeaderData)
          .setDataValidation(rule);
      }
    }

    // Setup comment row in header (if any)
    if (setup.RowHeaderComment > 0) {
      headerValues[setup.RowHeaderComment - 1][setup.ColHeaderTitle - 1] = "Comment:";
      targetSheet.getRange(
        setup.RowHeaderComment, setup.ColHeaderData,
        1, 4).merge();
    }

    // Setup data headers
    if (setup.ColRubric > 0)
      headerValues[setup.RowHeaderHeight - 1][setup.ColRubric - 1] = "Rubric";
    if (setup.ColCriteria > 0)
      headerValues[setup.RowHeaderHeight - 1][setup.ColCriteria - 1] = "Criteria";
    if (setup.ColTag > 0)
      headerValues[setup.RowHeaderHeight - 1][setup.ColTag - 1] = "Tag";

    if (setup.ColCheckmark > 0) {
      headerValues[setup.RowHeaderHeight - 1][setup.ColCheckmark - 1] = "✔/✘";
      targetSheet.getRange(setup.RowHeaderHeight, setup.ColCheckmark).setHorizontalAlignment("center");
    }

    if (setup.ColGrade > 0)
      headerValues[setup.RowHeaderHeight - 1][setup.ColGrade - 1] = "Grade";

    if (setup.ColActive > 0)
      headerValues[setup.RowHeaderHeight - 1][setup.ColActive - 1] = "Active";

    headerRange.setValues(headerValues);
    targetSheet.setFrozenRows(setup.RowHeaderHeight);
  }

  /**
   * Add a block of rubrics & criteria
   * @param {GoogleAppsScript.Spreadsheet.Sheet} targetSheet - The sheet to add rubrics block to
   * @param {LibRubrics.Rubric[]} rubrics - The rubrics to add rows etc for
   */
  export function SetupRubricsBlock(
    targetSheet: GoogleAppsScript.Spreadsheet.Sheet,
    rubrics: LibRubrics.Rubric[],
    setup: PageStudentDetails.StudentDetailsSetup
  ) {

    const rubricStartRow = setup.RowHeaderHeight + 1;
    const width = PageStudentDetails.GetHighestColumnNumber(setup);

    const startColumn = Math.min(...LibUtils.GetArrayOfFilteredObjectPropertyValues(setup, "Col"));

    const dataRange = targetSheet.getRange(
      rubricStartRow, startColumn,
      targetSheet.getMaxRows() - setup.RowHeaderHeight,
      width);
    const dataValues = dataRange.getValues();


    // -- RUBRICS ROWS
    let row = 0;

    rubrics.forEach(rubric => {
      let rubricBlockStartRow = rubricStartRow + row;

      dataValues[row][setup.ColRubric - startColumn] = rubric.name;

      // Insert rows from criteria
      rubric.criteria.forEach(criterion => {
        if (setup.ColCriteria > 0)
          dataValues[row][setup.ColCriteria - startColumn] = criterion.name;
        if (setup.ColTag > 0)
          dataValues[row][setup.ColTag - startColumn] = criterion.tag;
        if (setup.ColCheckmark > 0)
          dataValues[row][setup.ColCheckmark - startColumn] = "✘";
        if (setup.ColGrade > 0)
          dataValues[row][setup.ColGrade - startColumn] = criterion.grade;
        if (setup.ColActive > 0)
          dataValues[row][setup.ColActive - startColumn] = criterion.active;
        row++;
      });

      // "Grade" on its own row
      if (setup.GradeForEachRubric) {

        dataValues[row][setup.ColCriteria - startColumn] = "Grade";
        dataValues[row][setup.ColTag - startColumn] = rubric.gradeTag;
        // grading row only active if there are any (some) active criteria
        dataValues[row][setup.ColActive - startColumn] = rubric.criteria.some(criterion => criterion.active);
        row += 2;

      } else {
        row++;
      }


      // When done, format the block
      FormatRubricBlock(targetSheet, rubric.criteria, rubricBlockStartRow, setup)
    });

    // -- COMMENT ROW
    if (setup.CommentFooter) {

      dataValues[row + 1][setup.ColCriteria - startColumn] = "Comment";
      dataValues[row + 1][setup.ColTag - startColumn] = "comment";

      dataRange.offset(row + 1, setup.ColCriteria - startColumn, 1, 1)
        .setHorizontalAlignment("right")
        .setFontWeight("bold")
        .offset(0,
          2, // 2 cols to the right
          1,
          3 // width
        ) // get writing box
        // TODO: Four magic numbers; not ideal
        .setBackground(_EditBoxColor)
        .merge();
    }

    // -- FINALIZING
    dataRange.setValues(dataValues);

    // General formatting
    dataRange.setWrap(true);
    dataRange.setVerticalAlignment("top");

    // ADD FILTER
    SetFilter(rubrics, dataRange, setup);
  }

  /**
 * Add formatting to a rubric's block
 * @param studentGradingSheet - The sheet where the formattin's taking place
 * @param numCriteria - Number of criteria rows
 * @param rubricBlockStartRow - The row where the rubric's block starts
 */
  function FormatRubricBlock(
    studentGradingSheet: GoogleAppsScript.Spreadsheet.Sheet,
    criteria: LibRubrics.Criteria[],
    rubricBlockStartRow: number,
    setup: StudentDetailsSetup
  ) {

    // Rubric label block
    const height = criteria.length + (setup.GradeForEachRubric ? 1 : 0);

    studentGradingSheet.getRange(rubricBlockStartRow, setup.ColRubric, height, 1)
      .merge()
      .setBackground("#EFEFEF")
      .setFontWeight("bold");

    // Checkboxes
    studentGradingSheet.getRange(rubricBlockStartRow, setup.ColCheckmark, criteria.length, 1)
      .setHorizontalAlignment("center")
      .insertCheckboxes("✔", "✘");

    studentGradingSheet.getRange(rubricBlockStartRow, setup.ColGrade, criteria.length, 1)
      .setHorizontalAlignment("center");

    // Grade sub-block
    if (setup.GradeForEachRubric) {

      studentGradingSheet.getRange(rubricBlockStartRow + criteria.length, setup.ColCriteria, 1, 1)
        .setHorizontalAlignment("right")
        .setFontWeight("bold");

      studentGradingSheet.getRange(rubricBlockStartRow + criteria.length, setup.ColCheckmark, 1, 1)
        .setHorizontalAlignment("center")
        .setFontWeight("bold")
        .setBackground(_EditBoxColor);
    }
  }

  /**
   * Add a filter to a rubrics block
   * @param rubrics - The rubrics data
   * @param dataRange - The range where the rubric blocks were added
   */
  function SetFilter(
    rubrics: LibRubrics.Rubric[],
    dataRange: GoogleAppsScript.Spreadsheet.Range,
    setup: StudentDetailsSetup
  ) {
    // Count number of criteria
    const totalHeight =
      LibRubrics.CountCriteria(rubrics)
      + rubrics.length * (setup.GradeForEachRubric ? 2 : 1);
    // Add (maybe) 1 for the grade and 1 for spacing, for each rubric

    const firstColumn = Math.min(...LibUtils.GetArrayOfFilteredObjectPropertyValues(setup, "Col"));
    const lastColumn = Math.max(...LibUtils.GetArrayOfFilteredObjectPropertyValues(setup, "Col"));
    const totalWidth = lastColumn - firstColumn + 1;

    // Create filter range
    let filterRange = dataRange.offset(-1, 0, totalHeight, totalWidth);
    let filter = filterRange.createFilter();

    // Hide inactive criteria, maybe
    if (setup.ColActive > 0) {
      const criteria = SpreadsheetApp.newFilterCriteria().setHiddenValues(["FALSE"]);
      filter.setColumnFilterCriteria(setup.ColActive, criteria);
    }
  }

  //#endregion

  export function GetHighestColumnNumber(setup: StudentDetailsSetup) {
    return Math.max(
      setup.ColActive,
      setup.ColCheckmark,
      setup.ColCriteria,
      setup.ColGrade,
      setup.ColRubric,
      setup.ColTag
    );
  }

  /* ---------------------------------------------------------------------------
    TRANSFERRING DATA
  ----------------------------------------------------------------------------*/
  //#region Transferring

  /**
   * Insert Student data from some other source, using criteria tags to match
   * with student detail sheet rows
   * @param student The student data to insert
   * @param targetDetailsSheet The sheet to insert it into
   */
  export function InsertStudentDataRubrics(
    student: LibStudents.StudentData,
    targetDetailsSheet: GoogleAppsScript.Spreadsheet.Sheet,
    setup: StudentDetailsSetup
  ): void {

    if (!student.gradingData) {
      Browser.msgBox("Student has no data!");
      return;
    }

    const localData = GetRubricsData(targetDetailsSheet, setup);

    // Setup quick index of tags and row numbers for easy lookup
    const tagRowNumbers = new Map<string, number>();

    localData.values.forEach((row, rowNum) => {
      tagRowNumbers.set("" + row[setup.ColTag - 1], rowNum);
    });
    // Browser.msgBox("" + Array.from(tagRowNumbers.keys()));

    // TODO: Do some checking here (What kind? What was I thinking?)

    // Go through the rubrics, get grades from local data
    student.gradingData.rubrics.forEach(rubric => {
      rubric.criteria.forEach(criterion => {

        // Find the row with the corresponding tag
        const rowNum = tagRowNumbers.get(criterion.tag);
        if (rowNum === undefined) {
          Browser.msgBox(`No row found for criterion '${criterion.name}'`);
          return;
        }

        // Set the row's checkmark status
        localData.values[rowNum][setup.ColCheckmark - 1] =
          criterion.studentPassed ? "✔" : "✘";
      });

      // Set the grade
      if (setup.GradeForEachRubric) {
        const rowNum = tagRowNumbers.get(rubric.gradeTag);
        if (rowNum === undefined) return;
        localData.values[rowNum][setup.ColCheckmark - 1] = rubric.studentGrade;
      }
    });

    // Set the comment
    if (setup.CommentFooter) {
      const rowNum = tagRowNumbers.get("comment");
      if (rowNum) {
        localData.values[rowNum][setup.ColCheckmark - 1] = student.gradingData.comment;
      }
    }


    // Insert the data
    localData.range.setValues(
      localData.values
    )
  }

  export function GetStudentGradingData(
    rubrics: LibRubrics.Rubric[],
    studentDetailsSheet: GoogleAppsScript.Spreadsheet.Sheet,
    setup: StudentDetailsSetup
  ): LibStudents.GradingData {

    // Get rubrics from rubrics page
    const data: LibStudents.GradingData = {
      rubrics: JSON.parse(JSON.stringify(rubrics)),
      comment: ""
    }

    if (data.rubrics.length == 0) { Browser.msgBox("No rubrics found") }

    // Get the local values
    const localData = GetRubricsData(studentDetailsSheet, setup);

    // Setup quick index of tags and row numbers for easy lookup
    const tagRowNumbers = new Map<string, number>();

    localData.values.forEach((row, rowNum) => {
      tagRowNumbers.set("" + row[setup.ColTag - 1], rowNum);
    });

    // Go through the rubrics, set grades from local data
    data.rubrics.forEach(rubric => {
      rubric.criteria.forEach(criterion => {

        // Find the row with the corresponding tag
        const rowNum = tagRowNumbers.get(criterion.tag);
        if (rowNum === undefined) {
          Browser.msgBox(`No row found for criterion '${criterion.name}'`);
          return
        };

        // Set passed/not passed
        criterion.studentPassed =
          localData.values[rowNum][setup.ColCheckmark - 1] == "✔" ? true : false;
      });

      // Set the grade
      const rowNum = tagRowNumbers.get(rubric.gradeTag);
      if (rowNum === undefined) return;
      rubric.studentGrade = localData.values[rowNum][setup.ColCheckmark - 1];
    });

    // -- Get the comment
    if (setup.RowHeaderComment >= 0) {
      data.comment = studentDetailsSheet.getRange(
        setup.RowHeaderComment,
        setup.ColHeaderData,
      ).getValue();
    }

    // Return the data
    return data;
  }


  /**
   * Get the entire rubrics block (range+values) of a student grading sheet
   * @param {GoogleAppsScript.Spreadsheet.Sheet} studentGradingSheet - The student grading sheet
   * @returns {RangeValuePair} A value-range pair
   */
  function GetRubricsData(
    studentGradingSheet: GoogleAppsScript.Spreadsheet.Sheet,
    setup: StudentDetailsSetup
  ): LibGSheets.RangeValuePair {

    const gradingDataRange = studentGradingSheet
      .getRange(setup.RowHeaderHeight + 1, 1, // Start at the row below the header
        studentGradingSheet.getLastRow() - setup.RowHeaderHeight, // Get all the rows, minus the header
        GetHighestColumnNumber(setup)
      ); // Find the rightmost column

    return {
      values: gradingDataRange.getValues(),
      range: gradingDataRange
    };
  }

  //#endregion

  /* ---------------------------------------------------------------------------
    INTERFACES
  ----------------------------------------------------------------------------*/
  //#region Interfaces
  export interface StudentDetailsSetup {
    ColRubric: number;
    ColCriteria: number;
    ColTag: number;
    ColCheckmark: number;
    ColGrade: number;
    ColActive: number;
    ColHeaderData: number;
    ColHeaderTitle: number;
    RowHeaderHeight: number;
    RowHeaderName: number;
    RowHeaderComment: number;

    CommentFooter: boolean;
    GradeForEachRubric: boolean;
  }
  //#endregion

}