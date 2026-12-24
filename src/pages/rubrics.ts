import { LibRubrics } from "../libs/rubrics.js";


// This page should act as SSOT for rubrics
export namespace PageRubrics {

  const _RubricsSheetName = "_RUBRICS";

  export const setup: RubricColumnSetup = {
    ColRubricTitle: 1,
    ColCriteriaName: 2,
    ColCriteriaGrade: 3,
    ColCriteriaActive: 4,
  }

  /**
   * Get an array of Rubrics and criteria from a rubrics setup sheet
   * @param rubricsSheet {GoogleAppsScript.Spreadsheet.Sheet}
   * @returns {LibRubrics.Rubric[]}
   */
  export function GetRubrics(rubricsSheet: GoogleAppsScript.Spreadsheet.Sheet): LibRubrics.Rubric[] {

    let rubricsData: string[][] = rubricsSheet.getRange(
      1, 1,
      rubricsSheet.getLastRow(),
      rubricsSheet.getLastColumn()
    ).getValues();

    let rubrics: LibRubrics.Rubric[] = [];
    let currentRubric: LibRubrics.Rubric | undefined = undefined;

    rubricsData.forEach(rubricDataRow => {

      // Check if rubric column contains a new rubric title
      if (rubricDataRow[setup.ColRubricTitle - 1] !== "") {
        currentRubric = {
          name: rubricDataRow[setup.ColRubricTitle - 1],
          criteria: [],
          gradeTag: LibRubrics.GetSafeTagName(rubricDataRow[setup.ColRubricTitle - 1]) + "grade"
        }
        rubrics.push(currentRubric);
      }

      // Criteria
      if (rubricDataRow[setup.ColCriteriaName - 1] !== ""
        && rubricDataRow[setup.ColCriteriaGrade - 1] !== ""
        && currentRubric
      ) {
        currentRubric.criteria.push(
          {
            name: rubricDataRow[setup.ColCriteriaName - 1],
            tag: LibRubrics.GetSafeTagName(
              rubricDataRow[setup.ColCriteriaName - 1]
            ),
            grade: rubricDataRow[setup.ColCriteriaGrade - 1],
            active: rubricDataRow[setup.ColCriteriaActive - 1] ? true : false
          }
        )
      }
    });

    return rubrics;
  }

  /**
   * Get the default rubrics sheet (defined by _RubricsSheetName) from a spreadsheet file
   * @param spreadsheet 
   * @returns 
   */
  export function GetDefaultRubricsSheet(spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet):
    GoogleAppsScript.Spreadsheet.Sheet | null {

    return spreadsheet.getSheetByName(_RubricsSheetName);
  }

  /*----------------------------------------------------------------------------
    INTERFACES
  ----------------------------------------------------------------------------*/
  //#region Interfaces
  export interface RubricColumnSetup {
    ColRubricTitle: number,
    ColCriteriaName: number,
    ColCriteriaGrade: number,
    ColCriteriaActive: number,
  }
  //#endregion

}