type CellValue = string | number | boolean | null;

interface RowObject {
  [propertyName: string]: unknown;
}

/**
 * Add objects as rows at the end of an Excel table.
 * @param tableName The name of the table.
 * @param rows The objects to add as rows.
 * @returns The number of added rows, or -1 if the table does not exist.
 */
function main(
  workbook: ExcelScript.Workbook,
  tableName: string,
  rows: object[]
): number {
  const table = workbook.getTable(tableName);
  if (!table) {
    return -1;
  }

  if (rows.length === 0) {
    return 0;
  }

  const columnNames = table
    .getColumns()
    .map((column) => column.getName());

  const rowValues: CellValue[][] = rows.map((item) => {
    const row = item as RowObject;

    return columnNames.map((columnName) =>
      toTableCellValue(row[columnName])
    );
  });

  /*
   * The official addRows() type does not include null, so use a type assertion.
   * The assertion is removed at runtime, so null values remain unchanged.
   */
  table.addRows(
    -1,
    rowValues as (string | number | boolean)[][]
  );
  return rows.length;
}

/**
 * Keep null values unchanged. Convert undefined values to empty strings.
 */
function toTableCellValue(value: unknown): CellValue {
  if (value === null) {
    return null;
  }

  if (value === undefined) {
    return "";
  }

  if (
    typeof value === "string" ||
    typeof value === "number" ||
    typeof value === "boolean"
  ) {
    return value;
  }

  return String(value);
}
