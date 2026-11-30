/** Workbook: sheets (ordered), defined names, document properties, calc settings, style pool. */
import { looksLikeCellRef } from './address';
import { DuplicateNameError, InvalidDefinedNameError, InvalidSheetNameError, InvalidValueError } from './errors';
import { MAX_DEFINED_NAME, MAX_SHEET_NAME } from './limits';
import type { DateMode } from './date';
import type { PackageWriteContext } from './extensions';
import { StylePool } from '../styles/intern';
import { Worksheet } from './worksheet';
import type { WorksheetOptions } from './worksheet';

export interface DocumentProperties {
  creator?: string;
  lastModifiedBy?: string;
  title?: string;
  subject?: string;
  keywords?: string;
  description?: string;
  category?: string;
  company?: string;
  manager?: string;
  created?: Date;
  modified?: Date;
  /** Custom document properties (File → Info → Properties → Advanced → Custom). */
  custom?: Record<string, string | number | boolean | Date>;
}

export interface CalcProperties {
  /** Ask Excel to recalculate all formulas when the file is opened (default true). */
  fullCalcOnLoad: boolean;
}

export interface WorkbookOptions extends DocumentProperties {
  /** Use the 1904 date system (default false). */
  readonly date1904?: boolean;
  /** How JS Dates map to Excel serials: UTC components (default) or local components. */
  readonly dateMode?: DateMode;
}

export interface WorkbookProtection {
  /** Prevent adding, deleting, moving, hiding or renaming sheets. */
  readonly lockStructure?: boolean;
  readonly lockWindows?: boolean;
  /** Plain-text password (hashed with Excel's legacy 16-bit hash on write — deters, does not secure). */
  readonly password?: string;
  /** Already-hashed password (hex), as read from a file. */
  readonly passwordHash?: string;
}

export interface DefinedName {
  readonly name: string;
  /** Formula text without "=", e.g. "Sheet1!$A$1:$B$10" or "0.2". */
  readonly ref: string;
  /** Sheet scope; undefined = workbook scope. */
  readonly scope?: Worksheet;
  readonly hidden?: boolean;
  readonly comment?: string;
}

export interface DefinedNameOptions {
  readonly scope?: Worksheet;
  readonly hidden?: boolean;
  readonly comment?: string;
}

const FORBIDDEN_SHEET_CHARS = /[:\\/?*[\]]/;

function validateDefinedName(name: string): void {
  if (name.length === 0 || name.length > MAX_DEFINED_NAME) {
    throw new InvalidDefinedNameError(name, `must be 1–${MAX_DEFINED_NAME} characters`);
  }
  if (name.startsWith('_xlnm.')) return; // built-in names (Print_Area, _FilterDatabase…)
  if (!/^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u.test(name)) {
    throw new InvalidDefinedNameError(name, 'must start with a letter, "_" or "\\" and contain no spaces or symbols');
  }
  if (looksLikeCellRef(name)) throw new InvalidDefinedNameError(name, 'looks like a cell reference');
}

export class Workbook {
  readonly styles: StylePool = new StylePool();
  properties: DocumentProperties;
  calc: CalcProperties = { fullCalcOnLoad: true };
  date1904: boolean;
  dateMode: DateMode;
  /** 0-based index of the sheet shown when the file opens. */
  activeSheet = 0;
  /** Workbook structure protection, or undefined. */
  protection: WorkbookProtection | undefined;
  /**
   * VBA project of a macro-enabled workbook (.xlsm), kept byte-for-byte when a file is read and
   * written again. When set, the writer produces a macro-enabled package — save it as .xlsm.
   */
  vbaProject: Uint8Array | undefined;
  /** @internal Extra package parts written verbatim. */
  readonly extraParts: { readonly name: string; readonly data: Uint8Array; readonly contentType?: string }[] = [];
  /** @internal Package-level writers registered by feature modules (images in cells…), keyed for dedupe. */
  readonly writeHooks: Map<string, (ctx: PackageWriteContext) => void> = new Map();
  /** @internal Extra relationships for the package root and the workbook part. */
  readonly extraRelationships: {
    readonly root: { readonly type: string; readonly target: string }[];
    /** id = the id used inside extraWorkbookXml fragments (remapped on write). */
    readonly workbook: { readonly type: string; readonly target: string; readonly id?: string }[];
  } = { root: [], workbook: [] };
  /** @internal Raw workbook.xml fragments kept from a read file (r:id values are remapped on write). */
  readonly extraWorkbookXml: { readonly slot: 'externalReferences' | 'pivotCaches'; readonly xml: string }[] = [];

  private readonly sheetList: Worksheet[] = [];
  private readonly names: DefinedName[] = [];

  constructor(options: WorkbookOptions = {}) {
    const { date1904, dateMode, ...props } = options;
    this.date1904 = date1904 ?? false;
    this.dateMode = dateMode ?? 'utc';
    this.properties = props;
  }

  // ---------------------------------------------------------------- sheets

  get worksheets(): readonly Worksheet[] {
    return this.sheetList;
  }

  addWorksheet(name?: string, options?: WorksheetOptions): Worksheet {
    let n = name;
    if (n === undefined) {
      let i = this.sheetList.length + 1;
      while (this.sheetList.some((s) => s.name.toLowerCase() === `sheet${i}`)) i++;
      n = `Sheet${i}`;
    }
    this.assertSheetName(n);
    const ws = new Worksheet(this, n, options);
    this.sheetList.push(ws);
    return ws;
  }

  /** By name (case-insensitive) or 1-based position. */
  getWorksheet(nameOrPosition: string | number): Worksheet | undefined {
    if (typeof nameOrPosition === 'number') return this.sheetList[nameOrPosition - 1];
    const lower = nameOrPosition.toLowerCase();
    return this.sheetList.find((s) => s.name.toLowerCase() === lower);
  }

  removeWorksheet(sheet: Worksheet | string): void {
    const ws = typeof sheet === 'string' ? this.getWorksheet(sheet) : sheet;
    const i = ws ? this.sheetList.indexOf(ws) : -1;
    if (i < 0) return;
    this.sheetList.splice(i, 1);
    for (let j = this.names.length - 1; j >= 0; j--) if (this.names[j]?.scope === ws) this.names.splice(j, 1);
    if (this.activeSheet >= this.sheetList.length) this.activeSheet = Math.max(0, this.sheetList.length - 1);
  }

  /** Move a sheet to a new 0-based position. */
  moveWorksheet(sheet: Worksheet, index: number): void {
    const i = this.sheetList.indexOf(sheet);
    if (i < 0) return;
    if (!Number.isInteger(index) || index < 0 || index >= this.sheetList.length) {
      throw new InvalidValueError(`Sheet position ${index} is out of range`);
    }
    this.sheetList.splice(i, 1);
    this.sheetList.splice(index, 0, sheet);
  }

  /** Throws when `name` is not a valid, unique sheet name. */
  assertSheetName(name: string, self?: Worksheet): void {
    if (name.length === 0 || name.length > MAX_SHEET_NAME) {
      throw new InvalidSheetNameError(name, `must be 1–${MAX_SHEET_NAME} characters`);
    }
    if (FORBIDDEN_SHEET_CHARS.test(name)) throw new InvalidSheetNameError(name, 'cannot contain : \\ / ? * [ ]');
    if (name.startsWith("'") || name.endsWith("'")) {
      throw new InvalidSheetNameError(name, 'cannot start or end with an apostrophe');
    }
    if (name.toLowerCase() === 'history') throw new InvalidSheetNameError(name, '"History" is reserved by Excel');
    const lower = name.toLowerCase();
    if (this.sheetList.some((s) => s !== self && s.name.toLowerCase() === lower)) {
      throw new DuplicateNameError('worksheet', name);
    }
  }

  // ---------------------------------------------------------------- defined names

  get definedNames(): readonly DefinedName[] {
    return this.names;
  }

  /** Add a named range/constant. Names are unique per scope (case-insensitive). */
  addDefinedName(name: string, ref: string, options: DefinedNameOptions = {}): DefinedName {
    validateDefinedName(name);
    if (options.scope && !this.sheetList.includes(options.scope)) {
      throw new InvalidValueError('Defined name scope must be a worksheet of this workbook');
    }
    if (this.getDefinedName(name, options.scope, true)) throw new DuplicateNameError('defined name', name);
    const body = ref.startsWith('=') ? ref.slice(1) : ref;
    if (body.length === 0) throw new InvalidDefinedNameError(name, 'reference is empty');
    const entry: DefinedName = {
      name,
      ref: body,
      ...(options.scope ? { scope: options.scope } : {}),
      ...(options.hidden ? { hidden: true } : {}),
      ...(options.comment ? { comment: options.comment } : {}),
    };
    this.names.push(entry);
    return entry;
  }

  /** @internal Reader path: keep a name from a file as-is (no validation). */
  addDefinedNameRaw(entry: DefinedName): void {
    this.names.push(entry);
  }

  /** Look up a name in a sheet scope (falling back to workbook scope unless `exact`). */
  getDefinedName(name: string, scope?: Worksheet, exact = false): DefinedName | undefined {
    const lower = name.toLowerCase();
    const inScope = this.names.find((n) => n.scope === scope && n.name.toLowerCase() === lower);
    if (inScope || exact || !scope) return inScope;
    return this.names.find((n) => n.scope === undefined && n.name.toLowerCase() === lower);
  }

  removeDefinedName(name: string, scope?: Worksheet): void {
    const lower = name.toLowerCase();
    const i = this.names.findIndex((n) => n.scope === scope && n.name.toLowerCase() === lower);
    if (i >= 0) this.names.splice(i, 1);
  }
}

export function createWorkbook(options?: WorkbookOptions): Workbook {
  return new Workbook(options);
}
