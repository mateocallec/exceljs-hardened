// ES module entry point for browser bundlers, over the same bundle as `require`.
// Keep the names in sync with lib/exceljs.browser.js.
import ExcelJS from './dist/exceljs.min.js';

export default ExcelJS;
export const {
  Workbook,
  ValueType,
  FormulaType,
  RelationshipType,
  DocumentType,
  ReadingOrder,
  ErrorValue,
} = ExcelJS;
