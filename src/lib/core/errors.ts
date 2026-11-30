/** Typed errors. Every error thrown on purpose by the library extends OurExcelError. */

export class OurExcelError extends Error {
  readonly code: string;
  constructor(code: string, message: string) {
    super(message);
    this.name = new.target.name;
    this.code = code;
  }
}

export class InvalidAddressError extends OurExcelError {
  constructor(address: string) {
    super('INVALID_ADDRESS', `Invalid cell or range address: "${address}"`);
  }
}

export class InvalidSheetNameError extends OurExcelError {
  constructor(name: string, reason: string) {
    super('INVALID_SHEET_NAME', `Invalid worksheet name "${name}": ${reason}`);
  }
}

export class DuplicateNameError extends OurExcelError {
  constructor(kind: string, name: string) {
    super('DUPLICATE_NAME', `A ${kind} named "${name}" already exists`);
  }
}

export class InvalidValueError extends OurExcelError {
  constructor(message: string) {
    super('INVALID_VALUE', message);
  }
}

export class OverlappingMergeError extends OurExcelError {
  constructor(range: string, existing: string) {
    super('OVERLAPPING_MERGE', `Merge ${range} overlaps existing merge ${existing}`);
  }
}

export class InvalidDefinedNameError extends OurExcelError {
  constructor(name: string, reason: string) {
    super('INVALID_DEFINED_NAME', `Invalid defined name "${name}": ${reason}`);
  }
}

export class TooManyStylesError extends OurExcelError {
  constructor(limit: number) {
    super('TOO_MANY_STYLES', `Excel supports at most ${limit} unique cell formats`);
  }
}

export interface ValidationIssue {
  readonly code: string;
  readonly message: string;
  readonly sheet?: string;
}

export class WorkbookValidationError extends OurExcelError {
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
export class InvalidFileError extends OurExcelError {
  constructor(message: string) {
    super('INVALID_FILE', message);
  }
}

/** A reader safety limit was exceeded (zip bomb, too many entries, XML too deep…). */
export class LimitExceededError extends OurExcelError {
  constructor(message: string) {
    super('LIMIT_EXCEEDED', message);
  }
}

/** The input tried something unsafe (path traversal, DTD, reserved keys…). */
export class SecurityError extends OurExcelError {
  constructor(message: string) {
    super('SECURITY', message);
  }
}

export class XmlParseError extends OurExcelError {
  constructor(message: string, position: number) {
    super('XML_PARSE', `${message} (at offset ${position})`);
  }
}

/** Compound-file container: password-protected XLSX or legacy .xls. */
export class EncryptedWorkbookError extends OurExcelError {
  constructor() {
    super(
      'ENCRYPTED_OR_LEGACY',
      'The file is an OLE compound document: either a password-protected workbook or a legacy .xls file. ' +
        'Pass `{ password }` to readXlsx (or use decryptWorkbook from our-excel/crypto); read .xls files with readXls from our-excel/legacy.',
    );
  }
}

export class UnsupportedFeatureError extends OurExcelError {
  constructor(message: string) {
    super('UNSUPPORTED', message);
  }
}
