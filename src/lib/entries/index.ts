/** `excel-forge` — core model only (no I/O). Import `excel-forge/writer` / `excel-forge/reader` for files. */
export { createWorkbook, Workbook } from '../core/workbook';
export type {
  CalcProperties, DefinedName, DefinedNameOptions, DocumentProperties, WorkbookOptions, WorkbookProtection,
} from '../core/workbook';
export { Worksheet } from '../core/worksheet';
export { fillFormula } from '../core/fill-formula';
export type { FrozenPanes, SheetState, SheetView, WorksheetOptions } from '../core/worksheet';
export { Row } from '../core/row';
export { Column } from '../core/column';
export { Cell } from '../core/cell';
export {
  columnToLetters, formatAddress, formatRange, lettersToColumn, parseAddress, parseRange, quoteSheetName,
} from '../core/address';
export type { CellRef, RangeRef } from '../core/address';
export { dateToSerial, serialToDate, timeToSerial } from '../core/date';
export { durationToSerial, getDuration, serialToDuration, setDuration } from '../core/duration';
export type { DateMode, DateOptions } from '../core/date';
export { ERROR_VALUES, getValueType, isCellError, isFormula, isHyperlink, isRichText, valueToText } from '../core/types';
export type {
  CellError, CellType, CellValue, ErrorCode, FormulaValue, HyperlinkValue, RichTextRun, RichTextValue, ScalarValue,
} from '../core/types';
export * from '../core/errors';
export type { FeatureHandler, ReaderFeature, SheetReadContext, SheetWriteContext, WorksheetSlot } from '../core/extensions';
export type {
  Alignment, Border, BorderSide, BorderStyle, Color, Fill, Font, GradientFill, GradientStop, PatternFill, PatternType,
  Protection, SolidFill, Style, UnderlineStyle,
} from '../styles/model';
export { isDateFormat } from '../styles/builtin-numfmts';
