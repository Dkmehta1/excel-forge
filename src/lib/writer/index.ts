/** `writeXlsx(workbook)` — serializes a Workbook to XLSX bytes. */
import type { Workbook } from '../core/workbook';
import { ContentType, ContentTypes } from '../opc/content-types';
import { PartRegistry } from '../opc/part-names';
import { RelType, RelationshipSet, relsPathFor } from '../opc/relationships';
import { utf8Encode } from '../platform/bytes';
import { stylesXml } from '../styles/serialize';
import { assembleZip, compressEntry } from '../zip/writer';
import type { PreparedEntry, ZipWriteOptions } from '../zip/writer';
import { SharedStrings } from './shared-strings';
import { writeSheetPart } from './sheet-part';
import { checkWorkbook, hasFormulas } from './validate';
import { appPropsXml, corePropsXml, customPropsXml, workbookXml } from './workbook-part';

export interface WriteOptions {
  /** ZIP compression. Default `deflate` (falls back to `store` without CompressionStream). */
  readonly compression?: 'deflate' | 'store';
  /** Use the shared strings table (default) or inline strings. */
  readonly sharedStrings?: boolean;
  /** Run `validate()` before writing (default true). */
  readonly validate?: boolean;
  /** Timestamp used for document properties when not set on the workbook. */
  readonly now?: Date;
  /** Write a template (.xltx) instead of a workbook. */
  readonly template?: boolean;
  /** Force ZIP64 records (added automatically when the package needs them). */
  readonly zip64?: boolean;
  /** Password-to-open (Agile AES-256 encryption). The encryption code loads only when set. */
  readonly password?: string;
  /**
   * Omit the optional cell reference () on cells that directly follow the previous cell of their
   * row. Much smaller and faster for big sheets; valid per ECMA-376 and read by Excel and this
   * library, but some third-party readers (e.g. ExcelJS) need  on every cell. Default false.
   */
  readonly compactRefs?: boolean;
}

const TEMPLATE_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml';
const MACRO_CT = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const MACRO_TEMPLATE_CT = 'application/vnd.ms-excel.template.macroEnabled.main+xml';
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const CUSTOM_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties';

export async function writeXlsx(workbook: Workbook, options: WriteOptions = {}): Promise<Uint8Array> {
  let formulas = options.validate !== false ? checkWorkbook(workbook) : hasFormulas(workbook);
  const zip: ZipWriteOptions = { ...(options.compression ? { compression: options.compression } : {}), ...(options.zip64 ? { zip64: true } : {}) };
  const now = options.now ?? new Date();
  const ct = new ContentTypes();
  const parts = new PartRegistry(); // extra parts added by features
  const sst = options.sharedStrings === false ? null : new SharedStrings();
  const dateStyles = new Map<number, number>();
  const wbRels = new RelationshipSet();
  const prepared = new Map<string, PreparedEntry>();
  const sheetNames: string[] = [];
  const meta = { dynamic: false };

  let activeTab = workbook.activeSheet;
  if (workbook.worksheets[activeTab]?.state !== 'visible') {
    activeTab = Math.max(0, workbook.worksheets.findIndex((s) => s.state === 'visible'));
  }

  // 0) Package-level feature parts (they may assign cell metadata the sheets then reference).
  const metadata = { richValues: 0 };
  const pivotCaches: string[] = [];
  for (const p of workbook.extraParts) parts.reserve(p.name);
  for (const ws of workbook.worksheets) ws.cellVm = undefined; // stale `vm` from a read file; hooks set fresh ones
  for (const hook of workbook.writeHooks.values()) {
    hook({ workbook, parts, contentTypes: ct, addWorkbookRel: (type, target) => wbRels.add(type, target), metadata, pivotCaches });
  }
  // Hooks may add cells, so look again if they ran and nothing was found before them.
  if (!formulas && workbook.writeHooks.size) formulas = hasFormulas(workbook);
  // The `_xlfn.` prefix table only loads for workbooks that contain formulas.
  const prefix = formulas ? (await import('../core/formula-names')).addFunctionPrefixes : undefined;

  // 1) Sheets: generated and compressed in one pipeline, one sheet at a time.
  const sheetRelIds: string[] = [];
  for (const [i, ws] of workbook.worksheets.entries()) {
    const partName = `xl/worksheets/sheet${i + 1}.xml`;
    const rels = new RelationshipSet();
    const chunks = writeSheetPart(ws, i, i === activeTab, { sst, parts, contentTypes: ct, dateStyles, meta, prefix, ...(options.compactRefs ? { compactRefs: true } : {}) }, rels);
    prepared.set(partName, await compressEntry(partName, chunks, zip));
    sheetNames.push(partName);
    if (rels.size) {
      const relsName = relsPathFor(partName);
      prepared.set(relsName, await compressEntry(relsName, utf8Encode(rels.toXml()), zip));
      sheetNames.push(relsName);
    }
    ct.addOverride(partName, ContentType.worksheet);
    sheetRelIds.push(wbRels.add(RelType.worksheet, `worksheets/sheet${i + 1}.xml`));
  }

  // 2) Parts that depend on what the sheets produced (styles interned for dates, shared strings).
  if (meta.dynamic || metadata.richValues) {
    const { metadataXml } = await import('./extras');
    parts.add('xl/metadata.xml', utf8Encode(metadataXml(meta.dynamic, metadata.richValues)));
    ct.addOverride('xl/metadata.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml');
    parts.addWorkbookRel('http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata', 'metadata.xml');
  }
  wbRels.add(RelType.styles, 'styles.xml');
  ct.addOverride('xl/styles.xml', ContentType.styles);
  const tail: [string, Uint8Array][] = [['xl/styles.xml', utf8Encode(stylesXml(workbook.styles))]];
  if (workbook.styles.usesCheckboxes) {
    // Checkbox cells reference this feature property bag from their cell format (Excel 365 / 2024).
    const { FEATURE_BAG } = await import('./extras');
    tail.push(['xl/featurePropertyBag/featurePropertyBag.xml', utf8Encode(FEATURE_BAG)]);
    ct.addOverride('xl/featurePropertyBag/featurePropertyBag.xml', 'application/vnd.ms-excel.featurepropertybag+xml');
    wbRels.add('http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag', 'featurePropertyBag/featurePropertyBag.xml');
  }
  if (sst && sst.size) {
    wbRels.add(RelType.sharedStrings, 'sharedStrings.xml');
    ct.addOverride('xl/sharedStrings.xml', ContentType.sharedStrings);
    tail.push(['xl/sharedStrings.xml', sst.toBytes()]);
  }
  const vba = workbook.vbaProject;
  ct.addOverride(
    'xl/workbook.xml',
    vba ? (options.template ? MACRO_TEMPLATE_CT : MACRO_CT) : options.template ? TEMPLATE_CT : ContentType.workbook,
  );
  if (vba) {
    tail.push(['xl/vbaProject.bin', vba]);
    ct.addOverride('xl/vbaProject.bin', 'application/vnd.ms-office.vbaProject');
    wbRels.add(VBA_REL, 'vbaProject.bin');
  }
  const custom = customPropsXml(workbook);
  ct.addOverride('docProps/core.xml', ContentType.coreProperties);
  ct.addOverride('docProps/app.xml', ContentType.extendedProperties);
  for (const p of workbook.extraParts) {
    if (!prepared.has(p.name)) parts.add(p.name, p.data);
    if (p.contentType) ct.addOverride(p.name, p.contentType);
  }

  const rootRels = new RelationshipSet();
  rootRels.add(RelType.officeDocument, 'xl/workbook.xml');
  rootRels.add(RelType.coreProperties, 'docProps/core.xml');
  rootRels.add(RelType.extendedProperties, 'docProps/app.xml');
  if (custom) {
    rootRels.add(CUSTOM_REL, 'docProps/custom.xml');
    ct.addOverride('docProps/custom.xml', 'application/vnd.openxmlformats-officedocument.custom-properties+xml');
  }
  for (const r of workbook.extraRelationships.root) rootRels.add(r.type, r.target);
  const idMap = new Map<string, string>();
  for (const r of workbook.extraRelationships.workbook) {
    const id = wbRels.add(r.type, r.target);
    if (r.id) idMap.set(r.id, id);
  }
  for (const r of parts.workbookRels) wbRels.add(r.type, r.target);

  const head: [string, Uint8Array][] = [
    ['[Content_Types].xml', utf8Encode(ct.toXml())],
    ['_rels/.rels', utf8Encode(rootRels.toXml())],
    ['docProps/core.xml', utf8Encode(corePropsXml(workbook, now))],
    ['docProps/app.xml', utf8Encode(appPropsXml(workbook))],
    ...(custom ? [['docProps/custom.xml', utf8Encode(custom)] as [string, Uint8Array]] : []),
    ['xl/workbook.xml', utf8Encode(workbookXml(workbook, sheetRelIds, activeTab, idMap, pivotCaches))],
    ['xl/_rels/workbook.xml.rels', utf8Encode(wbRels.toXml())],
  ];
  const rest: [string, Uint8Array][] = [...tail, ...parts.list().map((p): [string, Uint8Array] => [p.name, p.data])];
  const compressed = await Promise.all([...head, ...rest].map(([name, data]) => compressEntry(name, data, zip)));
  const byName = new Map(compressed.map((p, i) => [[...head, ...rest][i]?.[0] as string, p]));

  // 3) Archive order: [Content_Types].xml first, then package/workbook parts, then sheets.
  const order = [...head.map(([n]) => n), ...tail.map(([n]) => n), ...sheetNames, ...parts.list().map((p) => p.name)];
  const out = assembleZip(order.map((n) => (byName.get(n) ?? prepared.get(n)) as PreparedEntry), zip);
  if (options.password === undefined) return out;
  const { encryptWorkbook } = await import('../crypto/index');
  return encryptWorkbook(out, options.password);
}
