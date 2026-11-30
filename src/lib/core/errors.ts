/** Typed errors. Every error thrown on purpose by the library extends ExcelForgeError. */

export class ExcelForgeError extends Error {
  readonly code: string;
  constructor(code: string, message: string) {
    super(message);
    this.name = new.target.name;
    this.code = code;
  }
}

export class InvalidAddressError extends ExcelForgeError {
  constructor(address: string) {
    super('INVALID_ADDRESS', `Invalid cell or range address: "${address}"`);
  }
}

export class InvalidSheetNameError extends ExcelForgeError {
  constructor(name: string, reason: string) {
    super('INVALID_SHEET_NAME', `Invalid worksheet name "${name}": ${reason}`);
  }
}

export class DuplicateNameError extends ExcelForgeError {
  constructor(kind: string, name: string) {
    super('DUPLICATE_NAME', `A ${kind} named "${name}" already exists`);
  }
}

export class InvalidValueError extends ExcelForgeError {
  constructor(message: string) {
    super('INVALID_VALUE', message);
  }
}

export class OverlappingMergeError extends ExcelForgeError {
  constructor(range: string, existing: string) {
    super('OVERLAPPING_MERGE', `Merge ${range} overlaps existing merge ${existing}`);
  }
}

export class InvalidDefinedNameError extends ExcelForgeError {
  constructor(name: string, reason: string) {
    super('INVALID_DEFINED_NAME', `Invalid defined name "${name}": ${reason}`);
  }
}

export class TooManyStylesError extends ExcelForgeError {
  constructor(limit: number) {
    super('TOO_MANY_STYLES', `Excel supports at most ${limit} unique cell formats`);
  }
}

export interface ValidationIssue {
  readonly code: string;
  readonly message: string;
  readonly sheet?: string;
}

export class WorkbookValidationError extends ExcelForgeError {
  readonly issues: readonly ValidationIssue[];
  constructor(issues: readonly ValidationIssue[]) {
    const first = issues[0];
    super(
      'WORKBOOK_INVALID',
      `Workbook is not valid for Excel (${issues.length} issue${issues.length === 1 ? '' : 's'})` +
        (first ? `: ${first.message}` : ''),
    );
    this.issues = issues;
  }
}

/** The input is not a ZIP / XLSX package or the package is malformed. */
export class InvalidFileError extends ExcelForgeError {
  constructor(message: string) {
    super('INVALID_FILE', message);
  }
}

/** A reader safety limit was exceeded (zip bomb, too many entries, XML too deep…). */
export class LimitExceededError extends ExcelForgeError {
  constructor(message: string) {
    super('LIMIT_EXCEEDED', message);
  }
}

/** The input tried something unsafe (path traversal, DTD, reserved keys…). */
export class SecurityError extends ExcelForgeError {
  constructor(message: string) {
    super('SECURITY', message);
  }
}

export class XmlParseError extends ExcelForgeError {
  constructor(message: string, position: number) {
    super('XML_PARSE', `${message} (at offset ${position})`);
  }
}

/** Compound-file container: password-protected XLSX or legacy .xls. */
export class EncryptedWorkbookError extends ExcelForgeError {
  constructor() {
    super(
      'ENCRYPTED_OR_LEGACY',
      'The file is an OLE compound document: either a password-protected workbook or a legacy .xls file. ' +
        'Pass `{ password }` to readXlsx (or use decryptWorkbook from excel-forge/crypto); read .xls files with readXls from excel-forge/legacy.',
    );
  }
}

export class UnsupportedFeatureError extends ExcelForgeError {
  constructor(message: string) {
    super('UNSUPPORTED', message);
  }
}
