// ES module entry point for Node.js. It wraps the CommonJS build, so that `import` and
// `require` share the same classes. Keep the names in sync with lib/exceljs.nodejs.js.
import ExcelJS from './excel.js';

export default ExcelJS;
export const {
  Workbook,
  ModelContainer,
  stream,
  utils,
  ValueType,
  FormulaType,
  RelationshipType,
  DocumentType,
  ReadingOrder,
  ErrorValue,
} = ExcelJS;
