/**
 * Sheet protection (`excel-forge/protection`). Cells stay editable only where their style has
 * `protection: { locked: false }`. Workbook structure protection is `workbook.protection`.
 *
 * Passwords use Excel's legacy hash: protection deters accidental edits, it is not security.
 */
import type { FeatureHandler, ReaderFeature } from '../core/extensions';
import { legacyPasswordHash } from '../core/password';
import type { Worksheet } from '../core/worksheet';
import { formatAttrs } from '../xml/writer';
import { parseBool } from '../xml/values';

/** What users may still do while the sheet is protected (all false unless noted). */
export interface SheetPermissions {
  /** Default true. */
  readonly selectLockedCells?: boolean;
  /** Default true. */
  readonly selectUnlockedCells?: boolean;
  readonly formatCells?: boolean;
  readonly formatColumns?: boolean;
  readonly formatRows?: boolean;
  readonly insertColumns?: boolean;
  readonly insertRows?: boolean;
  readonly insertHyperlinks?: boolean;
  readonly deleteColumns?: boolean;
  readonly deleteRows?: boolean;
  readonly sort?: boolean;
  readonly autoFilter?: boolean;
  readonly pivotTables?: boolean;
  readonly editObjects?: boolean;
  readonly editScenarios?: boolean;
}

export interface SheetProtectionOptions extends SheetPermissions {
  readonly password?: string;
  /** Pre-computed hash (kept when a protected file is read and written again). */
  readonly passwordHash?: string;
}

interface ProtectionData {
  options: SheetProtectionOptions | null;
}

const ACTIONS = [
  'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks',
  'deleteColumns', 'deleteRows', 'sort', 'autoFilter', 'pivotTables',
] as const;

export const sheetProtectionHandler: FeatureHandler<ProtectionData> = {
  key: 'sheetProtection',
  slot: 'sheetProtection',
  create: (): ProtectionData => ({ options: null }),
  isEmpty: (d: ProtectionData): boolean => d.options === null,
  writeSheet(ctx, d: ProtectionData): void {
    const o = d.options;
    if (!o) return;
    // OOXML attributes say what is *locked*: allowing an action writes "0".
    const attrs: Record<string, string | boolean | undefined> = {
      password: o.password ? legacyPasswordHash(o.password) : o.passwordHash,
      sheet: true,
      objects: !o.editObjects,
      scenarios: !o.editScenarios,
      selectLockedCells: o.selectLockedCells === false,
      selectUnlockedCells: o.selectUnlockedCells === false,
    };
    for (const a of ACTIONS) if (o[a]) attrs[a] = '0';
    ctx.xml.raw(`<sheetProtection${formatAttrs(attrs)}/>`);
  },
};

export function protectSheet(sheet: Worksheet, options: SheetProtectionOptions = {}): void {
  sheet.extension(sheetProtectionHandler).options = { ...options };
}

export function unprotectSheet(sheet: Worksheet): void {
  sheet.extension(sheetProtectionHandler).options = null;
}

export function getSheetProtection(sheet: Worksheet): SheetProtectionOptions | null {
  return sheet.extension(sheetProtectionHandler).options;
}

/** Reader feature: `readXlsx(bytes, { features: [protectionReader] })`. */
export const protectionReader: ReaderFeature = {
  key: 'sheetProtection',
  elements: ['sheetProtection'],
  readSheet({ sheet, xml }): void {
    const a = xml.attrs;
    if (!parseBool(a['sheet'])) return;
    const o: Record<string, string | boolean> = {};
    if (a['password']) o['passwordHash'] = a['password'];
    if (a['objects'] !== undefined && !parseBool(a['objects'])) o['editObjects'] = true;
    if (a['scenarios'] !== undefined && !parseBool(a['scenarios'])) o['editScenarios'] = true;
    if (parseBool(a['selectLockedCells'])) o['selectLockedCells'] = false;
    if (parseBool(a['selectUnlockedCells'])) o['selectUnlockedCells'] = false;
    for (const act of ACTIONS) if (a[act] !== undefined && !parseBool(a[act], true)) o[act] = true;
    protectSheet(sheet, o as SheetProtectionOptions);
  },
};
