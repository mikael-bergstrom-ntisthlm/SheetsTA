import { LibGClassroom } from "../libs/classroom.js";
import { LibConfig } from "../libs/config.js";
import { LibRubrics } from "../libs/rubrics.js";
import { LibGSheets } from "../libs/sheets.js";
import { LibStudents } from "../libs/students.js";
import { LibUtils } from "../libs/utils.js";
import { PageResponse } from "./response.js";
import { PageRubrics } from "./rubrics.js";

export namespace PageGradingOverview {

  const _GradingOverviewSheetName = "OVERVIEW";

  export const setup: GradingOverviewSetup = {
    ColAssignmentName: 1,
    ColClassroomID: 1,
    ColCourseID: 2,
    ColFullName: 7,
    ColOutput: 8,

    ColSpanAssignmentName: 4,

    RowAssignmentName: 1,
    RowRubricTitle: 1,
    RowCriteriaActive: 2,
    RowGrade: 3,
    RowTag: 4,
    RowHeading: 5,
    RowDataStart: 6, // TODO: Shouldn't this just be the highest row + 1?
  };

  export const studentColumnSetup: LibStudents.StudentDataColumnSetup = {
    courseName: { title: "Classroom", num: 1 },
    courseId: { title: "Course ID", num: 2 },
    name: { title: "Name", num: 3 },
    surname: { title: "Surname", num: 4 },
    email: { title: "E-mail", num: 5 },
    id: { title: "UserID", num: 6 }
  }

  export function GetDefaultGradingOverviewSheet(spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet):
    GoogleAppsScript.Spreadsheet.Sheet | null {

    return spreadsheet.getSheetByName(_GradingOverviewSheetName);
  }

  /* ---------------------------------------------------------------------------
    SETUP
  ----------------------------------------------------------------------------*/
  //#region Setup
  export namespace Setup {
    export function Setup(
      spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet,
      config: LibConfig.Config
    ) {
      // TODO: Add some sort of warning if there's already (grading) data
      //          remove existing grading data


      const gradingOverviewSheet = LibGSheets.CreateOrGetSheet(
        _GradingOverviewSheetName,
        spreadsheet, false
      );

      // -- PREP

      LibGSheets.ClearSheet(gradingOverviewSheet, true);

      const rubricsSheet = PageRubrics.GetDefaultRubricsSheet(spreadsheet);
      if (!rubricsSheet) return;

      // Get rubrics
      let rubrics = PageRubrics.GetRubrics(rubricsSheet);

      // -- SETUP

      // -- Width
      let rosterHeaders = LibUtils.ObjectArrayToValueArray([], studentColumnSetup)[0]
      let totalWidth = rosterHeaders.length + 2 // 2 because we add "full name" and "output"
        + LibRubrics.GetTotalSizeNeeded(rubrics) + 4; // 4 for "comment", "response" and 1 empty at the end.

      // TODO: Ideally make the 2 and the 4 be calculated instead of magic numbers

      LibGSheets.SetSheetWidth(gradingOverviewSheet, totalWidth);

      // -- Setup headers

      // Top-left quadrant
      SetupRosterHeader(gradingOverviewSheet);
      SetupAssignmentName("[Assignment name]", gradingOverviewSheet);

      // Top-right quadrant
      let startColumn = gradingOverviewSheet.getLastColumn() + 1;
      SetupRubricHeader(gradingOverviewSheet, startColumn, rubrics);

      // -- Set overall visuals
      FormatHeader(gradingOverviewSheet);

      // -- Setup data areas

      // Bottom-left area
      SetupRosterArea(gradingOverviewSheet);

      AddRoster(config, gradingOverviewSheet)
    }

    function SetupRosterArea(gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet) {
      let fullNameRange = gradingOverviewSheet.getRange(
        setup.RowDataStart, setup.ColFullName,
        gradingOverviewSheet.getMaxRows() - setup.RowDataStart
      );

      fullNameRange.setFormula(`=${String.fromCharCode(64 + studentColumnSetup.surname.num)}${setup.RowDataStart} & " " & ${String.fromCharCode(64 + studentColumnSetup.name.num)}${setup.RowDataStart}`);

      fullNameRange.setBackground("#d9d9d9");
    }

    export function UpdateActiveCriteriaFromTemplate(spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet) {
      const gradingOverviewSheet = GetDefaultGradingOverviewSheet(spreadsheet);
      const rubricsSheet = PageRubrics.GetDefaultRubricsSheet(spreadsheet);

      if (!gradingOverviewSheet || !rubricsSheet) return;

      let rubrics = PageRubrics.GetRubrics(rubricsSheet);

      // Get the range we need
      let rubricHeaderRange = gradingOverviewSheet.getRange(
        setup.RowCriteriaActive, 1,
        1, gradingOverviewSheet.getLastColumn()
      );
      let rubricHeaderRangeValues = rubricHeaderRange.getValues();

      // -- Make a map of which column belongs to which tag
      const tagColNumbers = MakeTagColNumberMap(gradingOverviewSheet);

      // -- Go through all rubrics, insert checkmarks & grades
      rubrics.forEach(rubric => {
        rubric.criteria.forEach(criterion => {
          // Find the column with a matching tag
          const colNumber = tagColNumbers.get(criterion.tag);
          if (colNumber === undefined) {
            Browser.msgBox(`No column found for criterion '${criterion.name}'`);
            return;
          }

          rubricHeaderRangeValues[0][colNumber] = criterion.active
        });
      });

      rubricHeaderRange.setValues(rubricHeaderRangeValues);
    }

    function SetupRosterHeader(gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet) {

      // Prepare headers
      let rosterHeaders = LibUtils.ObjectArrayToValueArray([], studentColumnSetup)[0];
      rosterHeaders.push("Full name");
      rosterHeaders.push("Output");

      // Freeze rows & columns to create quadrants
      gradingOverviewSheet.setFrozenColumns(rosterHeaders.length);
      gradingOverviewSheet.setFrozenRows(setup.RowDataStart - 1);

      // Setup roster headings (top-left quadrant)
      let headerRange = gradingOverviewSheet.getRange(setup.RowTag, 1, 2, rosterHeaders.length);
      let headerRangeValues = headerRange.getValues();

      // 0 is the tag row, 1 is the human-readable header row
      headerRangeValues[0] = rosterHeaders.map(
        v => LibRubrics.GetSafeTagName(v)
      );
      headerRangeValues[1] = rosterHeaders;

      headerRange.setValues(headerRangeValues);

      gradingOverviewSheet.setColumnWidth(studentColumnSetup.name.num, 150);
      gradingOverviewSheet.setColumnWidth(studentColumnSetup.surname.num, 150);
      gradingOverviewSheet.setColumnWidth(setup.ColClassroomID, 150);
      gradingOverviewSheet.setColumnWidth(setup.ColFullName, 150);
      gradingOverviewSheet.setColumnWidth(setup.ColOutput, 50);

      gradingOverviewSheet.hideColumns(studentColumnSetup.id.num);
      gradingOverviewSheet.hideColumns(setup.ColCourseID);
      gradingOverviewSheet.hideColumns(studentColumnSetup.email.num);
    }

    function SetupAssignmentName(assignmentName: string, gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet) {

      gradingOverviewSheet.getRange(
        setup.RowAssignmentName, setup.ColAssignmentName,
        setup.RowTag - setup.RowAssignmentName,
        Math.min(gradingOverviewSheet.getFrozenColumns(), setup.ColSpanAssignmentName)
      ).merge()
        .setFontSize(24)
        .setFontWeight("bold")
        .setVerticalAlignment("top")
        .setValue(assignmentName);

    }

    function SetupRubricHeader(
      gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet,
      startColumn: number,
      rubrics: LibRubrics.Rubric[]) {

      // -- Get the range we need
      const totalWidthNeeded = LibRubrics.GetTotalSizeNeeded(rubrics) + 4;

      const rubricHeaderRange = gradingOverviewSheet.getRange(
        1, startColumn,
        5, totalWidthNeeded
      );
      const rubricHeaderRangeValues = rubricHeaderRange.getValues();

      let currentCol = 0;

      // -- Go through the rubrics
      rubrics.forEach(rubric => {

        FormatRubricSingleHeader(gradingOverviewSheet, startColumn + currentCol, rubric);

        // Set rubric heading
        rubricHeaderRangeValues[setup.RowRubricTitle - 1][currentCol]
          = rubric.name;

        // Insert criteria info
        rubric.criteria.forEach(criteria => {
          rubricHeaderRangeValues[setup.RowHeading - 1][currentCol]
            = criteria.name;
          rubricHeaderRangeValues[setup.RowTag - 1][currentCol]
            = criteria.tag;
          rubricHeaderRangeValues[setup.RowGrade - 1][currentCol]
            = criteria.grade;
          rubricHeaderRangeValues[setup.RowCriteriaActive - 1][currentCol]
            = criteria.active;

          currentCol++;
        });

        // -- Setup Grade column for rubric
        rubricHeaderRangeValues[setup.RowTag - 1][currentCol]
          = rubric.gradeTag;
        rubricHeaderRangeValues[setup.RowHeading - 1][currentCol]
          = "Grade";
        rubricHeaderRangeValues[setup.RowCriteriaActive - 1][currentCol]
          = true;


        currentCol += 2;
      });

      // -- Comment header
      const commentColNum = currentCol;
      rubricHeaderRangeValues[setup.RowHeading - 1][currentCol] = "Comment";
      rubricHeaderRangeValues[setup.RowTag - 1][currentCol] = "comment";

      currentCol += 2;

      // -- Response doc header
      const responseDocColNum = currentCol
      rubricHeaderRangeValues[setup.RowHeading - 1][responseDocColNum] = "RESPONSE";
      rubricHeaderRangeValues[setup.RowTag - 1][responseDocColNum] = PageResponse._ResponseDocTag;

      // -- Insert values into range
      rubricHeaderRange.setValues(rubricHeaderRangeValues);

      // -- Set column widths
      gradingOverviewSheet.setColumnWidth(startColumn + commentColNum, 200);
      gradingOverviewSheet.setColumnWidth(startColumn + commentColNum + 1, 20);
      gradingOverviewSheet.setColumnWidth(startColumn + responseDocColNum, 200);
    }

    function FormatRubricSingleHeader(gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet, rubricColumn: number, rubric: LibRubrics.Rubric) {
      // -- Rubric titles visuals
      let rubricTitleRange = gradingOverviewSheet.getRange(
        setup.RowRubricTitle, rubricColumn,
        1, rubric.criteria.length + 1);
      rubricTitleRange.merge();
      rubricTitleRange.setFontWeight("bold");

      // -- Criteria active checkboxes
      let criteriaCheckboxRange = gradingOverviewSheet.getRange(
        setup.RowCriteriaActive, rubricColumn,
        1, rubric.criteria.length + 1);
      criteriaCheckboxRange.insertCheckboxes();

      // -- Column widths
      gradingOverviewSheet.setColumnWidths(
        rubricColumn, rubric.criteria.length, 100
      );
      gradingOverviewSheet.setColumnWidth(
        rubricColumn + 1 + rubric.criteria.length, 20
      );
    }

    function FormatHeader(gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet) {
      let lastCol = gradingOverviewSheet.getLastColumn();
      let headingRange = gradingOverviewSheet.getRange(
        setup.RowHeading, 1, 1,
        lastCol);
      let tagRange = gradingOverviewSheet.getRange(
        setup.RowTag, 1, 1,
        lastCol);

      headingRange.setFontWeight("bold");
      headingRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
      tagRange.setFontSize(8)
        .setFontStyle("italic")
        .setWrap(true)
        .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
      tagRange.setFontStyle("italic");
    }
  }

  export function UpdateActiveCriteriaToTemplate() {
    // TODO: Implement
  }

  //#endregion

  /* ---------------------------------------------------------------------------
    COLUMN MANIPULATION
  ----------------------------------------------------------------------------*/
  //#region Column manipulation

  /**
   * Add a filtered column of submission links for each student to a grading overview sheet
   * @param gradingOverviewSheet - The grading overview sheet to add submission columns to
   * @param config - The config to use as source for submission info
   * @param typeFilter - The regexp to match against submission's type
   * @param mimeFilter - The regexp to match against submission's mime
   * @param urlFilter - The regexp to match against submission's url
   */
  export function AddSubmissionCategoryColumns(
    gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet,
    config: LibConfig.Config,
    filterCategory: LibGClassroom.SubmissionFilterProfile) {

    // Make one config per target sheet
    const configs: Map<string, LibConfig.Config> = LibConfig.ConfigSplitByTargetSheet(config);

    // Get a map of tags and colnums
    const tagColNumbers = MakeTagColNumberMap(gradingOverviewSheet);

    // Get the fold
    const lastColBeforeFold = gradingOverviewSheet.getFrozenColumns();

    // Get data for all the students
    const studentData = GetAllStudentsData(gradingOverviewSheet);

    // Go through all target sheets and their configs
    configs.forEach((config, targetSheetName) => {

      // Get all the submissions for this config
      const studentSubmissions = LibGClassroom.GetStudentSubmissions(config);

      // Get a column number to work with
      const colNum = GetOrCreateSubmissionCategoryColumn(
        targetSheetName,
        filterCategory,
        tagColNumbers,
        lastColBeforeFold,
        gradingOverviewSheet,
      );

      // Get & set up the column data range
      const colRange = gradingOverviewSheet.getRange(setup.RowDataStart, colNum, studentData.length);
      colRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
      const colValues = colRange.getValues();

      // For each student, see which submissions match its ID and also the filter category
      studentData.forEach((student, index) => {
        const matchingSubmissions = studentSubmissions.filter(submission => {
          if (submission.userID != student.id) return false;
          if (filterCategory.mimeFilter && !filterCategory.mimeFilter.test(submission.mime)) return false;
          if (filterCategory.typeFilter && !filterCategory.typeFilter.test(submission.type)) return false;
          if (filterCategory.urlFilter && !filterCategory.urlFilter.test(submission.url)) return false;
          return true;
        })

        // If there are multiple submissions matching; join their URLs with commas
        colValues[index] = [matchingSubmissions.map(submission => submission.url).join(',')]
      });

      // Insert values into the column data range
      colRange.setValues(colValues);
    });
  }

  /**
   * Find the column corresponding to a given submissions target sheet if it
   *  exists, otherwise create it.
   * @param targetSheetName - The submission target sheet name
   * @param filterCategory - The submission filter profile
   * @param tagColNumbers - A pre-calculated map of tags and their colum numbers
   * @param lastColBeforeFold - The pre-determined last frozen column
   * @param gradingOverviewSheet - The sheet to operate on
   * @returns The column's number (one-based)
   */
  function GetOrCreateSubmissionCategoryColumn(
    targetSheetName: string,
    filterCategory: LibGClassroom.SubmissionFilterProfile,
    tagColNumbers: Map<string, number>,
    lastColBeforeFold: number,
    gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet,
  ) {

    // Try to get the column, if it exists
    let existingColumn = GetSubmissionCategoryColumn(targetSheetName, filterCategory, tagColNumbers);

    // If it exists, return it
    if (existingColumn) return existingColumn + 1;

    // Create the column, if it doesn't exist
    gradingOverviewSheet.insertColumnAfter(lastColBeforeFold);
    const newColumnNum = lastColBeforeFold + 1;
    gradingOverviewSheet.setColumnWidth(newColumnNum, 100);

    const columnHeaderRange = gradingOverviewSheet.getRange(1,
      newColumnNum,
      setup.RowDataStart - 1
    );

    // Get the new column's values
    const values: string[][] = columnHeaderRange.getValues();
    values[setup.RowTag - 1] = [`${targetSheetName}|${filterCategory.name}`];
    values[setup.RowHeading - 1] = [targetSheetName];
    columnHeaderRange.setValues(values);

    return newColumnNum;
  }

  /**
   * Get the column number corresponding to a specific sheet name and submission
   *  filter profile. The column number is zero-based.
   * @param sheetName - The sheet name
   * @param filterProfile - The submission filter profile
   * @param tagColNumbers - A pre-calculated map of tags and their colum numbers
   * @returns Either a number, if a matching column exists, or undefined
   */
  function GetSubmissionCategoryColumn(
    sheetName: string,
    filterProfile: LibGClassroom.SubmissionFilterProfile,
    tagColNumbers: Map<string, number>
  ): number | undefined {

    for (const [tag, colNum] of tagColNumbers) {
      // Check if can be split
      const tagParts = tag.split("|", 2)
      if (tagParts.length < 2) continue;

      // Check if sheetName & filter category name matches
      const [tagSheetName, tagFilterCategoryName] = tagParts;
      if (sheetName != tagSheetName) continue;
      if (tagFilterCategoryName != filterProfile.name) continue;

      // If they all match, return the column number
      return colNum;
    }

    return;
  }

  // #endregion
  /* ---------------------------------------------------------------------------
    TRANSFERRING DATA
  ----------------------------------------------------------------------------*/
  //#region Transferring

  /**
   * Retrieve basic shallow info of all students from a grading overview sheet
   * Does not include data ranges or rubrics
   * @param {GoogleAppsScript.Spreadsheet.Sheet} gradingOverviewSheet - The grading overview sheet to get students from
   * @returns {StudentData[]} an array of student data
   */
  export function GetAllStudentsData(
    gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet
  ): LibStudents.StudentData[] {

    const studentsRange = gradingOverviewSheet.getRange(
      setup.RowDataStart, 1,
      gradingOverviewSheet.getLastRow() - setup.RowDataStart + 1,
      gradingOverviewSheet.getFrozenColumns()
    )

    return LibUtils.ValueArrayToObjectArray<LibStudents.StudentData, LibStudents.StudentDataColumnSetup>(
      studentsRange.getValues(),
      studentColumnSetup,
      LibStudents.PrototypeStudentData
    );
  }


  export function GetStudentDataRange(
    userID: string,
    colDataStart: number,
    gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet
  ): LibGSheets.RangeValuePair | undefined {

    // -- FIND THE RIGHT STUDENT
    const studentsData = GetAllStudentsData(gradingOverviewSheet);

    let studentRowNum = studentsData.findIndex(student => student.id === userID);
    if (studentRowNum < 0) { Browser.msgBox("Student ID not found"); return undefined; };

    // -- Get the student's data
    const studentData = GetGradingDataRow(
      studentRowNum, colDataStart, gradingOverviewSheet
    );

    return studentData;
  }

  /**
   * Insert rubric data for a specified user in the grading overview sheet
   * @param userID {string}
   * @param data {PageStudentDetails.GradingData}
   * @param gradingOverviewSheet {GoogleAppsScript.Spreadsheet.Sheet}
   * @returns 
   */
  export function InsertRubricData(
    userID: string,
    data: LibStudents.GradingData,
    gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet
  ) {

    // -- PREPARE

    // -- Make a map of which column belongs to which tag
    const tagColNumbers = MakeTagColNumberMap(gradingOverviewSheet);

    // Find the first column that contains a criteria
    //  Used b/ we don't want to destroy formulas of preeceding columns
    //  TODO: Examine how we can avoid this

    const colDataStart = GetFirstCriteriaColumnIndex(tagColNumbers, data) + 1;

    // -- FIND THE RIGHT STUDENT
    const studentData = GetStudentDataRange(userID, colDataStart, gradingOverviewSheet);
    if (studentData === undefined) return;

    // -- INSERT DATA

    // -- Check if there are already values
    if (!CheckOverwriteContents(studentData.values[0])) return;

    InsertGradingDataIntoValuesRow(data, studentData.values[0], tagColNumbers, colDataStart);

    // -- Re-insert values
    studentData.range.setValues(studentData.values);
  }

  /**
   * Takes some grading data and inserts the results (studentPassed mapped to 
   * "✔"/"✘") into an array (valuesRow).
   * Uses a map of tags-to-column-numbers to determine which index in the array 
   * each grading criterion result should be inserted into.
   * @param gradingData 
   * @param valuesRow 
   * @param tagColNumbers 
   * @param columnOffset 
   */
  export function InsertGradingDataIntoValuesRow(
    gradingData: LibStudents.GradingData,
    valuesRow: any[],
    tagColNumbers: Map<string, number>,
    columnOffset: number
  ) {
    // -- Go through all rubrics, insert checkmarks & grades
    gradingData.rubrics.forEach(rubric => {
      rubric.criteria.forEach(criterion => {

        // Find the column with a matching tag (including data start offset)
        let colNumber = (tagColNumbers.get(criterion.tag) ?? 0) - (columnOffset - 1);
        if (colNumber < 0) {
          Browser.msgBox(`No column found for criterion '${criterion.name}'`);
          return;
        }

        valuesRow[colNumber] = criterion.studentPassed ? "✔" : "✘";
      });

      // -- Set rubric grade
      let colNumber = (tagColNumbers.get(rubric.gradeTag) ?? 0) - (columnOffset - 1);
      if (colNumber < 0) return;

      valuesRow[colNumber] = rubric.studentGrade;
    });

    // -- Set comment

    // Find the right column, including data start offset
    let colNumber = (tagColNumbers.get("comment") ?? 0) - (columnOffset - 1); // TODO: This tag is bad b/c someone might use it accidentally
    if (colNumber < 0) {
      Browser.msgBox("No column found for comment");
    }
    else {
      valuesRow[colNumber] = gradingData.comment;
    }
  }

  /**
   * Get the details of a single user from the overview sheet, including rubrics
   * @param userID 
   * @param rubricsSheet 
   * @param gradingOverviewSheet 
   * @returns 
   */
  export function GetStudentDataRubrics(userID: string,
    rubricsSheet: GoogleAppsScript.Spreadsheet.Sheet,
    gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet): LibStudents.StudentData | null {

    // -- Make a map of which column belongs to which tag
    const tagColNumbers = MakeTagColNumberMap(gradingOverviewSheet);

    // -- Get the student data values

    // Find the right student
    const studentsData = GetAllStudentsData(gradingOverviewSheet);

    let studentRowNum = studentsData.findIndex(student => student.id === userID);
    if (studentRowNum < 0) { Browser.msgBox("Student ID not found"); return null; };

    const student = studentsData[studentRowNum];

    // Get the student's data
    const studentDataValues = gradingOverviewSheet.getRange(
      setup.RowDataStart + studentRowNum, // Student's row
      1,
      1, // only one row
      gradingOverviewSheet.getMaxColumns()
    ).getValues()[0].map(v => String(v));

    // -- Get the rubrics from the rubrics sheet
    student.gradingData = {
      rubrics: PageRubrics.GetRubrics(rubricsSheet),
      comment: ""
    }

    LibStudents.InsertRowDataIntoStudent(student, tagColNumbers, studentDataValues);

    return student;
  }

  export function GetAssignmentName(
    gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet
  ) {
    return String(gradingOverviewSheet.getRange(1, 1).getValue());
  }

  //#endregion


  /* -----------------------------------------------------------------------------
    ROSTER
  ------------------------------------------------------------------------------*/
  //#region Roster

  export function AddRoster(config: LibConfig.Config, gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet) {
    const localRosterRange = GetStudentsRange(gradingOverviewSheet);

    if (AreThereStudents(localRosterRange)) {
      let answer = Browser.msgBox("There are already values in the table. Overwrite?", Browser.Buttons.YES_NO);
      if (answer == "no") return;

      localRosterRange.clear();
    }

    const roster = LibGClassroom.GetRoster(config);
    const rosterValues = LibUtils.ObjectArrayToValueArray(roster, studentColumnSetup, false);
    let range = LibGSheets.InsertValuesAt(rosterValues, gradingOverviewSheet.getRange(setup.RowDataStart, 1));

    // Reset filter
    gradingOverviewSheet.getFilter()?.remove();

    range.offset(-1, 0,
      rosterValues.length + 1,
      gradingOverviewSheet.getLastColumn()
    ).createFilter();
  }

  export function AreThereStudents(localRosterRange: GoogleAppsScript.Spreadsheet.Range): boolean {
    const localRosterValues = localRosterRange.getValues();

    // Are there any rows where any of the cells have contents?
    let areStudents = localRosterValues.some(row => {
      return row.some(cell => cell != "")
    });

    return areStudents;
  }

  //#endregion


  /* -----------------------------------------------------------------------------
    HELPER FUNCTIONS
  ------------------------------------------------------------------------------*/
  //#region helper functions

  function GetStudentsRange(gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet) {
    const colNums = [
      setup.ColClassroomID, setup.ColCourseID,
      studentColumnSetup.email.num, studentColumnSetup.name.num,
      studentColumnSetup.surname.num, studentColumnSetup.id.num
    ] // TODO: It should be possible to do this programmatically

    const firstColumnWithStudentData: number = Math.min(...colNums);
    const lastColumnWithStudentData: number = Math.max(...colNums);

    const studentDataWidth = 1 + lastColumnWithStudentData - firstColumnWithStudentData;
    const studentAreaHeight = gradingOverviewSheet.getMaxRows()

    const localRosterRange = gradingOverviewSheet.getRange(
      setup.RowDataStart, firstColumnWithStudentData,
      studentAreaHeight, // numrows
      studentDataWidth // numcols
    )

    return localRosterRange;
  }

  function GetGradingDataRow(
    offset: number,
    colDataStart: number,
    gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet
  ): LibGSheets.RangeValuePair {

    const data = gradingOverviewSheet.getRange(
      setup.RowDataStart + offset,
      colDataStart,
      1, // only one row
      gradingOverviewSheet.getMaxColumns() - (colDataStart - 1)
    );

    return {
      range: data,
      values: data.getValues()
    }
  }

  /**
   * Creates a Map<string, number> from a grading overview sheet, where the keys
   *   are the tags and the values are the corresponding column number
   *   Column numbers are zero-based.
   * @param gradingOverviewSheet {GoogleAppsScript.Spreadsheet.Sheet} The grading overview sheet
   * @returns {Map<string, number>} The finished map
   */
  export function MakeTagColNumberMap(
    gradingOverviewSheet: GoogleAppsScript.Spreadsheet.Sheet
  ): Map<string, number> {

    // Get the tags-row from the overview sheet
    const tagsValues = gradingOverviewSheet.getRange(
      setup.RowTag,
      1,
      1, // only one row
      gradingOverviewSheet.getMaxColumns()
    ).getValues();

    const tagColNumbers = new Map<string, number>();

    tagsValues[0].forEach((col, colNum) => {
      if (col) {
        tagColNumbers.set("" + col, colNum);
      }
    });

    return tagColNumbers;
  }


  export function GetFirstCriteriaColumnIndex(
    tagColNumbers: Map<string, number>,
    gradingData: LibStudents.GradingData
  ): number {
    const allCriteria = LibRubrics.GetAllCriteria(gradingData.rubrics);
    return Math.min(...allCriteria.map(criteria => tagColNumbers.get(criteria.tag) ?? 0));
  }

  /**
   * Check if we should go ahead with overwriting the row's contents.
   * returns true if it's empty or if the user allows overwriting the
   * already existing contents
   * @param dataRow 
   * @returns 
   */
  function CheckOverwriteContents(
    dataRow: any[]
  ): boolean {

    const numValues = dataRow.filter(v => v.length != 0).length;
    if (numValues > 0) {
      const answer = Browser.msgBox(
        "Values already exist. Overwrite?",
        Browser.Buttons.YES_NO
      );
      if (answer == "no") {
        return false;
      }
    }
    return true;
  }

  //#endregion

  /*----------------------------------------------------------------------------
    INTERFACES
  ----------------------------------------------------------------------------*/
  //#region Interfaces
  export interface GradingOverviewSetup {
    ColAssignmentName: number,
    ColClassroomID: number,
    ColCourseID: number,
    ColFullName: number,
    ColOutput: number,

    ColSpanAssignmentName: number,

    RowAssignmentName: number,
    RowRubricTitle: number,
    RowCriteriaActive: number,
    RowGrade: number,
    RowTag: number,
    RowHeading: number,
    RowDataStart: number, // TODO: Shouldn't this just be the highest row + 1?
  }
  //#endregion

}