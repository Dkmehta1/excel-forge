/**
 * `readXlsx(input)` — parses an XLSX package into a Workbook. Usable without any writer code.
 * Untrusted input: ZIP and XML limits apply, DTDs are refused, targets are confined to the package.
 */
import type { DateMode } from '../core/date';
import { InvalidFileError } from '../core/errors';
import type { ReaderFeature } from '../core/extensions';
import { Workbook } from '../core/workbook';
import type { DefinedName, DocumentProperties, WorkbookProtection } from '../core/workbook';
import type { SheetState, Worksheet } from '../core/worksheet';
import { RelType, isRelType, relsPathFor, resolveTarget } from '../opc/relationships';
import { toBytes, utf8Decode } from '../platform/bytes';
import type { BinaryInput } from '../platform/bytes';
import { END, OPEN, XmlTokenizer } from '../xml/tokenizer';
import { parseBool, parseIntOr } from '../xml/values';
import { resolveLimits } from '../zip/limits';
import type { ReaderLimits } from '../zip/limits';
import { openZip } from '../zip/reader';
import type { ZipArchive } from '../zip/reader';
import { readSharedStringsStream } from './shared-strings';
import type { SharedString } from './shared-strings';
import { createSheetReader } from './sheet-part';
import { rootStartTag, streamSheetXml, tagName } from './xml-stream';
import { parseStyles } from './styles-part';
import type { ParsedStyles } from './styles-part';

export interface ReadOptions {
  /** Password of an encrypted (password-to-open) workbook. The decryption code loads only when set. */
  readonly password?: string;
  /** Override reader safety limits. */
  readonly limits?: Partial<ReaderLimits>;
  /** Optional feature parsers (e.g. `validationReader`). */
  readonly features?: readonly ReaderFeature[];
  /** How date serials become JS Dates (default 'utc'). */
  readonly dateMode?: DateMode;
  /** Convert numbers with a date format into Date objects (default true). */
  readonly cellDates?: boolean;
  /** Only load these sheets (by name). Others are not parsed. */
  readonly sheets?: readonly string[];
}

interface Rel {
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
}

async function readText(zip: ZipArchive, name: string): Promise<string> {
  return utf8Decode(await zip.read(name));
}

async function readRels(zip: ZipArchive, partName: string, limits: ReaderLimits): Promise<Map<string, Rel>> {
  const out = new Map<string, Rel>();
  const path = relsPathFor(partName);
  if (!zip.has(path)) return out;
  const tok = new XmlTokenizer(await readText(zip, path), limits);
  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN || tok.name !== 'Relationship') continue;
    const a = tok.attrs;
    const id = a['Id'];
    const type = a['Type'];
    const target = a['Target'];
    if (!id || !type || target === undefined) continue;
    const external = a['TargetMode'] === 'External';
    out.set(id, { type, target: external ? target : resolveTarget(partName, target), external });
  }
  return out;
}

function findRel(rels: ReadonlyMap<string, Rel>, type: string): Rel | undefined {
  for (const r of rels.values()) if (!r.external && isRelType(r.type, type)) return r;
  return undefined;
}

async function readCoreProps(zip: ZipArchive, path: string, limits: ReaderLimits, props: DocumentProperties): Promise<void> {
  const tok = new XmlTokenizer(await readText(zip, path), limits);
  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN || tok.depth < 2) continue;
    const name = tok.name;
    const text = tok.readText().trim();
    if (!text) continue;
    switch (name) {
      case 'creator': props.creator = text; break;
      case 'lastModifiedBy': props.lastModifiedBy = text; break;
      case 'title': props.title = text; break;
      case 'subject': props.subject = text; break;
      case 'keywords': props.keywords = text; break;
      case 'description': props.description = text; break;
      case 'category': props.category = text; break;
      case 'created':
      case 'modified': {
        const d = new Date(text);
        if (!Number.isNaN(d.getTime())) props[name] = d;
        break;
      }
    }
  }
}

async function readAppProps(zip: ZipArchive, path: string, limits: ReaderLimits, props: DocumentProperties): Promise<void> {
  const tok = new XmlTokenizer(await readText(zip, path), limits);
  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN || (tok.name !== 'Company' && tok.name !== 'Manager')) continue;
    const name = tok.name;
    const text = tok.readText().trim();
    if (!text) continue;
    if (name === 'Company') props.company = text;
    else props.manager = text;
  }
}

async function readCustomProps(zip: ZipArchive, path: string, limits: ReaderLimits): Promise<Record<string, string | number | boolean | Date>> {
  const out = Object.create(null) as Record<string, string | number | boolean | Date>;
  const tok = new XmlTokenizer(await readText(zip, path), limits);
  let name: string | undefined;
  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN) continue;
    if (tok.name === 'property') name = tok.attrs['name'];
    else if (name !== undefined && tok.depth >= 3 && !tok.selfClosing) {
      const kind = tok.name;
      const text = tok.readText();
      out[name] =
        kind === 'bool' ? text === 'true' || text === '1'
        : kind === 'filetime' || kind === 'date' ? new Date(text)
        : /^(i[1-8]|ui[1-8]|int|uint|r4|r8|decimal)$/.test(kind) ? Number(text)
        : text;
      name = undefined;
    }
  }
  return out;
}

interface SheetEntry {
  readonly name: string;
  readonly state: SheetState;
  readonly relId: string;
}

interface RawName {
  readonly name: string;
  readonly ref: string;
  readonly localSheetId: number | undefined;
  readonly hidden: boolean;
  readonly comment: string | undefined;
}

export async function readXlsx(input: BinaryInput, options: ReadOptions = {}): Promise<Workbook> {
  const limits = resolveLimits(options.limits);
  let bytes = await toBytes(input);
  if (options.password !== undefined) {
    const crypto = await import('../crypto/index');
    if (crypto.isEncrypted(bytes)) bytes = await crypto.decryptWorkbook(bytes, options.password);
  }
  const zip = await openZip(bytes, limits);

  // Locate the workbook part through the package relationships (works for Strict files too).
  const rootRels = await readRels(zip, '', limits);
  const officeDoc = findRel(rootRels, RelType.officeDocument);
  const wbPath = officeDoc?.target ?? 'xl/workbook.xml';
  if (!zip.has(wbPath)) throw new InvalidFileError('Not an XLSX workbook (xl/workbook.xml missing)');
  const wbRels = await readRels(zip, wbPath, limits);

  // workbook.xml
  const sheets: SheetEntry[] = [];
  const rawNames: RawName[] = [];
  let date1904 = false;
  let activeTab = 0;
  let protection: WorkbookProtection | undefined;
  const workbookXml = await readText(zip, wbPath);
  const wtok = new XmlTokenizer(workbookXml, limits);
  for (let t = wtok.next(); t !== END; t = wtok.next()) {
    if (t !== OPEN) continue;
    const a = wtok.attrs;
    switch (wtok.name) {
      case 'workbookPr':
        date1904 = parseBool(a['date1904']);
        break;
      case 'workbookProtection':
        protection = {
          ...(parseBool(a['lockStructure']) ? { lockStructure: true } : {}),
          ...(parseBool(a['lockWindows']) ? { lockWindows: true } : {}),
          ...(a['workbookPassword'] ? { passwordHash: a['workbookPassword'] } : {}),
        };
        break;
      case 'workbookView':
        activeTab = parseIntOr(a['activeTab'], 0);
        break;
      case 'sheet': {
        const state = a['state'] === 'hidden' || a['state'] === 'veryHidden' ? a['state'] : 'visible';
        const relId = a['r:id'] ?? a['id'];
        if (a['name'] !== undefined && relId !== undefined) sheets.push({ name: a['name'], state, relId });
        break;
      }
      case 'definedName': {
        const name = a['name'];
        const local = a['localSheetId'];
        const hidden = parseBool(a['hidden']);
        const comment = a['comment'];
        const ref = wtok.readText();
        if (name) rawNames.push({ name, ref, localSheetId: local === undefined ? undefined : parseIntOr(local, -1), hidden, comment });
        break;
      }
    }
  }

  const wb = new Workbook({ date1904, dateMode: options.dateMode ?? 'utc' });
  if (protection) wb.protection = protection;

  // Document properties
  const coreRel = findRel(rootRels, RelType.coreProperties);
  if (coreRel && zip.has(coreRel.target)) await readCoreProps(zip, coreRel.target, limits, wb.properties);
  const customRel = [...rootRels.values()].find((x) => !x.external && x.type.endsWith('/custom-properties'));
  if (customRel && zip.has(customRel.target)) wb.properties.custom = await readCustomProps(zip, customRel.target, limits);
  const vbaRel = [...wbRels.values()].find((x) => !x.external && x.type.endsWith('/vbaProject'));
  if (vbaRel && zip.has(vbaRel.target)) wb.vbaProject = await zip.read(vbaRel.target);
  const appRel = findRel(rootRels, RelType.extendedProperties);
  if (appRel && zip.has(appRel.target)) await readAppProps(zip, appRel.target, limits, wb.properties);

  // Styles and shared strings
  let styles: ParsedStyles | null = null;
  const stylesRel = findRel(wbRels, RelType.styles);
  if (stylesRel && zip.has(stylesRel.target)) styles = parseStyles(await readText(zip, stylesRel.target), limits, wb.styles);
  let sst: SharedString[] = [];
  const sstRel = findRel(wbRels, RelType.sharedStrings);
  if (sstRel && zip.has(sstRel.target)) sst = await readSharedStringsStream(zip.stream(sstRel.target), limits);

  const features = new Map<string, ReaderFeature>();
  for (const f of options.features ?? []) {
    for (const el of f.elements) {
      const prev = features.get(el);
      // Several features may watch the same self-closing element (e.g. <drawing> for images and charts).
      features.set(el, prev ? { key: `${prev.key}+${f.key}`, elements: [el], readSheet: (ctx) => { const sc = ctx.xml.selfClosing; prev.readSheet(ctx); if (sc) f.readSheet(ctx); } } : f);
    }
  }

  // Sheets, in workbook.xml order (never derived from part names).
  const only = options.sheets ? new Set(options.sheets.map((s) => s.toLowerCase())) : null;
  const byIndex: (Worksheet | undefined)[] = [];
  const loaded: { sheet: Worksheet; path: string; rels: ReadonlyMap<string, Rel> }[] = [];
  let selected = -1;
  for (const entry of sheets) {
    if (only && !only.has(entry.name.toLowerCase())) {
      byIndex.push(undefined);
      continue;
    }
    const rel = wbRels.get(entry.relId);
    if (!rel || rel.external || !isRelType(rel.type, RelType.worksheet)) {
      byIndex.push(undefined); // chart sheets, dialog sheets, macro sheets: not modelled yet
      continue;
    }
    const ws = wb.addWorksheet(entry.name, { state: entry.state });
    byIndex.push(ws);
    if (!zip.has(rel.target)) continue;
    const sheetRels = await readRels(zip, rel.target, limits);
    loaded.push({ sheet: ws, path: rel.target, rels: sheetRels });
    const deferred: (() => Promise<void>)[] = [];
    const linkTargets = new Map<string, string>();
    for (const [id, r] of sheetRels) if (isRelType(r.type, RelType.hyperlink)) linkTargets.set(id, r.target);
    const reader = createSheetReader(ws, {
      limits,
      sst,
      styles,
      date: { date1904, mode: options.dateMode ?? 'utc' },
      cellDates: options.cellDates ?? true,
      rels: linkTargets,
      features,
      sheetRels,
      readPart: (path) => readText(zip, path),
      readBinary: (path) => zip.read(path),
      defer: (task) => deferred.push(task),
    });
    // Streamed: head (cols, views...) → rows block by block → tail (merges, links, features).
    let rootTag = '';
    const streamed = await streamSheetXml(zip.stream(rel.target), {
      head(xml, prefix) {
        rootTag = rootStartTag(xml);
        reader.parse(`${xml}<${prefix}sheetData/></${tagName(rootTag)}>`);
      },
      rows: (src, to, prefix) => reader.scan(src, 0, to, prefix),
    });
    const res = reader.parse(streamed.found ? rootTag + streamed.rest : streamed.rest);
    for (const task of deferred) await task();
    if (res.tabSelected && selected < 0) selected = wb.worksheets.length - 1;
  }

  // Active sheet: workbookView.activeTab indexes the <sheets> list.
  const active = byIndex[activeTab];
  wb.activeSheet = active ? wb.worksheets.indexOf(active) : Math.max(0, selected);

  for (const n of rawNames) {
    if (n.name === '_xlnm._FilterDatabase') continue; // regenerated from autoFilter on write
    let scope: Worksheet | undefined;
    if (n.localSheetId !== undefined) {
      scope = byIndex[n.localSheetId];
      if (!scope) continue; // scoped to a sheet we did not load
    }
    const entry: DefinedName = {
      name: n.name,
      ref: n.ref,
      ...(scope ? { scope } : {}),
      ...(n.hidden ? { hidden: true } : {}),
      ...(n.comment ? { comment: n.comment } : {}),
    };
    wb.addDefinedNameRaw(entry);
  }

  // Package-level features (e.g. pass-through of parts we do not model).
  for (const f of options.features ?? []) {
    if (!f.readPackage) continue;
    await f.readPackage({
      workbook: wb,
      names: zip.names,
      has: (p) => zip.has(p),
      readBinary: (p) => zip.read(p),
      readText: (p) => readText(zip, p),
      workbookPath: wbPath,
      workbookXml,
      rootRels,
      workbookRels: wbRels,
      sheets: loaded,
    });
  }
  return wb;
}
