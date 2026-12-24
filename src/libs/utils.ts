export namespace LibUtils {

  export interface ColumnMetadata {
    title: string,
    num: number
  }

  export function ValueArrayToObjectArray<T extends Object, U extends Object>(values: string[][], map: U, prototypeObject: T): T[] {

    const result: T[] = [];
    const columnMap: Map<string, number> = new Map();

    // Map things out
    Object.entries(map).forEach(([columnId, columnData]: [string, ColumnMetadata]) => {
      columnMap.set(columnId, columnData.num);
    })

    // Go through the values
    values.forEach(row => {
      let obj: T = { ... prototypeObject}; // Shallow copy works because I know these interfaces are flat

      let hasData = false;

      // Go through the column map, examine the data in each corresponding cell of the current row
      columnMap.forEach((columnId, columnData) => {
        // Check if there's data at this column id
        if (row[columnId - 1].length > 0) hasData = true;
        else return;

        obj = Object.defineProperty(obj, columnData, { value: row[columnId - 1]})
      });

      if (hasData) result.push(obj);
    })

    return result;
  }

  export function ObjectArrayToValueArray<T extends Object, U extends Object>(data: T[], map: U, includeHeaders: boolean = true): string[][] {

    const result: string[][] = [];
    const columnMap: Map<string, number> = new Map();

    // Map things out, add headers
    const row: string[] = [];
    Object.entries(map).forEach(([columnId, columnData]: [string, ColumnMetadata]) => {
      row[columnData.num - 1] = columnData.title;
      columnMap.set(columnId, columnData.num);
    })

    if (includeHeaders) {
      result.push(row)
    }

    // Go through data
    data.forEach(item => {
      const row: string[] = [];

      // Get id and data from each item
      Object.entries(item).forEach(([itemId, itemData]: [string, string]) => {
        // Get the column number from the map by matching the itemId to the columnId
        const colNum = columnMap.get(itemId);
        if (colNum) {
          row[colNum - 1] = itemData;
        }
      });
      result.push(row);
    });

    return result;
  }



  export function GetUniqueDateStrings(dates: Date[], format: string) {
    const dateStrings: Set<string> = new Set(
      dates.map(date => {
        return Utilities.formatDate(date, Session.getScriptTimeZone(), format);
      })
    );
    return Array.from(dateStrings).sort();
  }

  export function GetArrayOfFilteredObjectPropertyValues(
    object: Object, startsWithText: string): any[] {
    return Object
      .entries(object)
      .filter(entry => entry[0].startsWith(startsWithText))
      .map(entry => entry[1])
  }


}