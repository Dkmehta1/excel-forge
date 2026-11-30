/**
 * Feature extension registry — how optional features stay tree-shakeable.
 *
 * The writer only knows a generic list of handlers attached to each worksheet. A feature module
 * (e.g. `validation`) registers its handler the first time it is used on a sheet; if an app never
 * calls the feature, nothing references the handler and the bundler drops it.
 */
import type { RelationshipSet } from '../opc/relationships';
import type { PartRegistry } from '../opc/part-names';
import type { ContentTypes } from '../opc/content-types';
import type { XmlSink } from '../xml/writer';
import type { XmlTokenizer } from '../xml/tokenizer';
import type { ValidationIssue } from './errors';
import type { Worksheet } from './worksheet';
import type { Workbook } from './workbook';
import type { Style } from '../styles/model';

/** Insertion points inside `<worksheet>` (CT_Worksheet order) that features may write into. */
export type WorksheetSlot =
  | 'sheetProtection'
  /** Replaces the plain <autoFilter> (and may add <sortState>) when a feature claims it. */
  | 'autoFilter'
  | 'conditionalFormatting'
  | 'dataValidations'
  | 'printOptions'
  | 'pageMargins'
  | 'pageSetup'
  | 'headerFooter'
  | 'rowBreaks'
  | 'colBreaks'
  | 'drawing'
  | 'legacyDrawing'
  | 'tableParts'
  /** Content of the single <extLst> at the end of the worksheet (x14 sparklines…). */
  | 'extLst';

export interface SheetWriteContext {
  readonly sheet: Worksheet;
  readonly xml: XmlSink;
  /** Relationships of the worksheet part. */
  readonly rels: RelationshipSet;
  /** Add extra package parts (xl/tables/table1.xml…). */
  readonly parts: PartRegistry;
  readonly contentTypes: ContentTypes;
  /** Index of the sheet in the workbook (0-based). */
  readonly sheetIndex: number;
}

export interface FeatureHandler<TData> {
  /** Unique key, e.g. "dataValidations". */
  readonly key: string;
  readonly slot: WorksheetSlot;
  create(): TData;
  /** Nothing to write → return false from isEmpty so the slot is skipped. */
  isEmpty(data: TData): boolean;
  writeSheet(ctx: SheetWriteContext, data: TData): void;
  validate?(sheet: Worksheet, data: TData): readonly ValidationIssue[];
}

export interface SheetReadContext {
  readonly sheet: Worksheet;
  /** Tokenizer positioned on the OPEN token of the element the feature claimed. */
  readonly xml: XmlTokenizer;
  /** Relationships of the worksheet part: id → resolved target (package path or external URL). */
  readonly rels: ReadonlyMap<string, { readonly type: string; readonly target: string; readonly external: boolean }>;
  /** Read another package part as text (limits apply). */
  readPart(path: string): Promise<string>;
  /** Differential format (conditional formatting style) by its index in the file. */
  dxf(index: number): Style | undefined;
  /** Read another package part as bytes (limits apply). */
  readBinary(path: string): Promise<Uint8Array>;
  /** Schedule async work (e.g. parsing a related part); awaited before readXlsx resolves. */
  defer(task: () => Promise<void>): void;
}

/** Workbook-level write context for `workbook.writeHooks` (parts that do not belong to one sheet). */
export interface PackageWriteContext {
  readonly workbook: Workbook;
  readonly parts: PartRegistry;
  readonly contentTypes: ContentTypes;
  /** Relationship from xl/workbook.xml (target relative to xl/); returns its id. */
  addWorkbookRel(type: string, target: string): string;
  /** Extra `<pivotCache>` elements for xl/workbook.xml. */
  readonly pivotCaches: string[];
  /** Shared xl/metadata.xml: number of rich values (images in cells…) the hook created. */
  readonly metadata: { richValues: number };
}

export interface PackageRel {
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
}

/** Context for package-level reader features (after all sheets and names are read). */
export interface PackageReadContext {
  readonly workbook: Workbook;
  readonly names: readonly string[];
  has(path: string): boolean;
  readBinary(path: string): Promise<Uint8Array>;
  readText(path: string): Promise<string>;
  readonly workbookPath: string;
  /** Raw text of workbook.xml. */
  readonly workbookXml: string;
  readonly rootRels: ReadonlyMap<string, PackageRel>;
  readonly workbookRels: ReadonlyMap<string, PackageRel>;
  readonly sheets: readonly { readonly sheet: Worksheet; readonly path: string; readonly rels: ReadonlyMap<string, PackageRel> }[];
}

export interface ReaderFeature {
  readonly key: string;
  /** Local names of the `<worksheet>` child elements this feature parses. */
  readonly elements: readonly string[];
  /** Must consume the element up to (and including) its CLOSE token. */
  readSheet(ctx: SheetReadContext): void;
  /** Optional package-level hook, run once after the whole workbook is read. */
  readPackage?(ctx: PackageReadContext): Promise<void>;
}
