type CellValue = string | number | boolean | null;

interface RowObject {
  [propertyName: string]: CellValue;
}

/**
 * Return the worksheet data as an array of objects.
 * The first row contains property names. The other rows contain values.
 */
function main(
  workbook: ExcelScript.Workbook,
  sheetName: string
): object[] {
  const worksheet = workbook.getWorksheet(sheetName);
  if (!worksheet) {
    return [];
  }

  // Ignore cells that have formatting but no value.
  const usedRange = worksheet.getUsedRange(true);
  if (!usedRange) {
    return [];
  }

  const values = usedRange.getValues();
  const valueTypes = usedRange.getValueTypes();

  // Property names start in column A and have no gaps.
  const headers: string[] = [];
  for (let columnIndex = 0; columnIndex < values[0].length; columnIndex++) {
    if (
      valueTypes[0][columnIndex] === ExcelScript.RangeValueType.empty
    ) {
      break;
    }

    headers.push(String(values[0][columnIndex]));
  }

  if (headers.length === 0 || values.length < 2) {
    return [];
  }

  const result: RowObject[] = [];

  for (let rowIndex = 1; rowIndex < values.length; rowIndex++) {
    const row: RowObject = {};

    for (let columnIndex = 0; columnIndex < headers.length; columnIndex++) {
      const value = values[rowIndex][columnIndex];
      const valueType = valueTypes[rowIndex][columnIndex];

      if (valueType === ExcelScript.RangeValueType.empty) {
        row[headers[columnIndex]] = null;
      } else if (typeof value === "number" || typeof value === "boolean") {
        row[headers[columnIndex]] = value;
      } else {
        row[headers[columnIndex]] = String(value);
      }
    }

    result.push(row);
  }

  return result;
}
