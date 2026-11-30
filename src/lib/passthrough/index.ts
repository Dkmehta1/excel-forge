/**
 * Pass-through (`excel-forge/passthrough`): keep the parts of a workbook this package does not model
 * — pivot tables and caches, external links, the theme, data connections, custom XML, XML maps,
 * the thumbnail — so read → edit → write does not lose them.
 *
 *   const wb = await readXlsx(bytes, { features: [passthrough] });
 *   wb.getWorksheet('Data')!.getCell('B2').value = 42;
 *   await writeXlsx(wb); // pivot tables, external links and theme are still there
 *
 * Parts are copied byte-for-byte with their own relationship parts; the workbook.xml elements that
 * point at them (<externalReferences>, <pivotCaches>) are kept and their relationship ids remapped.
 * calcChain is dropped on purpose (Excel rebuilds it).
 */
import type { PackageReadContext, ReaderFeature } from '../core/extensions';
import { relsPathFor, resolveTarget } from '../opc/relationships';
import { END, OPEN, XmlTokenizer } from '../xml/tokenizer';

const LIMITS = { maxXmlDepth: 64, maxAttributes: 1000, maxTextLength: 1 << 26 };

/** Workbook relationship types kept (matched on the last path segment, so Strict URIs work). */
const KEEP_WORKBOOK = new Set(['pivotCacheDefinition', 'externalLink', 'theme', 'connections', 'customXml', 'xmlMaps', 'slicerCache', 'timelineCache']);
const KEEP_SHEET = new Set(['pivotTable']);
const KEEP_ROOT = new Set(['thumbnail', 'customXml']);

const last = (type: string): string => type.slice(type.lastIndexOf('/') + 1);

function contentTypes(xml: string): { overrides: Map<string, string>; defaults: Map<string, string> } {
  const overrides = new Map<string, string>();
  const defaults = new Map<string, string>();
  const t = new XmlTokenizer(xml, LIMITS);
  for (let k = t.next(); k !== END; k = t.next()) {
    if (k !== OPEN) continue;
    const a = t.attrs;
    if (t.name === 'Override' && a['PartName'] && a['ContentType']) overrides.set(a['PartName'].replace(/^\//, '').toLowerCase(), a['ContentType']);
    else if (t.name === 'Default' && a['Extension'] && a['ContentType']) defaults.set(a['Extension'].toLowerCase(), a['ContentType']);
  }
  return { overrides, defaults };
}

/** Raw `<name>…</name>` element (optionally prefixed) from a document, prefix removed. */
function element(xml: string, name: string): string | undefined {
  for (let i = xml.indexOf(name); i >= 0; i = xml.indexOf(name, i + name.length)) {
    const lt = xml.lastIndexOf('<', i);
    const prefix = xml.slice(lt + 1, i);
    if (lt < 0 || (prefix !== '' && !/^[A-Za-z_][\w.-]*:$/.test(prefix))) continue;
    const after = xml.charCodeAt(i + name.length);
    if (after !== 62 && after !== 32 && after !== 47) continue;
    const close = `</${prefix}${name}>`;
    const end = xml.indexOf(close, i);
    const selfEnd = xml.indexOf('>', i);
    const raw = xml.charCodeAt(selfEnd - 1) === 47 ? xml.slice(lt, selfEnd + 1) : end < 0 ? undefined : xml.slice(lt, end + close.length);
    if (!raw) return undefined;
    return prefix ? raw.split(`<${prefix}`).join('<').split(`</${prefix}`).join('</') : raw;
  }
  return undefined;
}

async function keep(ctx: PackageReadContext): Promise<void> {
  const wb = ctx.workbook;
  const ct = ctx.has('[Content_Types].xml') ? contentTypes(await ctx.readText('[Content_Types].xml')) : { overrides: new Map<string, string>(), defaults: new Map<string, string>() };
  const typeOf = (path: string): string | undefined => ct.overrides.get(path.toLowerCase()) ?? ct.defaults.get(path.slice(path.lastIndexOf('.') + 1).toLowerCase());
  const copied = new Set<string>();

  const copy = async (path: string): Promise<void> => {
    const key = path.toLowerCase();
    if (copied.has(key) || !ctx.has(path)) return;
    copied.add(key);
    const contentType = typeOf(path);
    wb.extraParts.push(contentType ? { name: path, data: await ctx.readBinary(path), contentType } : { name: path, data: await ctx.readBinary(path) });
    const rels = relsPathFor(path);
    if (!ctx.has(rels)) return;
    const relsText = await ctx.readText(rels);
    wb.extraParts.push({ name: rels, data: new TextEncoder().encode(relsText) });
    const t = new XmlTokenizer(relsText, LIMITS);
    for (let k = t.next(); k !== END; k = t.next()) {
      const a = t.attrs;
      if (k === OPEN && t.name === 'Relationship' && a['Target'] && a['TargetMode'] !== 'External') await copy(resolveTarget(path, a['Target']));
    }
  };

  // Workbook-level parts, keeping their relationship ids for the fragments below.
  const wbDir = ctx.workbookPath.slice(0, ctx.workbookPath.lastIndexOf('/') + 1);
  for (const [id, rel] of ctx.workbookRels) {
    if (rel.external || !KEEP_WORKBOOK.has(last(rel.type))) continue;
    await copy(rel.target);
    const target = rel.target.startsWith(wbDir) ? rel.target.slice(wbDir.length) : `/${rel.target}`;
    wb.extraRelationships.workbook.push({ type: rel.type, target, id });
  }
  for (const slot of ['externalReferences', 'pivotCaches'] as const) {
    const xml = element(ctx.workbookXml, slot);
    if (xml) wb.extraWorkbookXml.push({ slot, xml });
  }

  // Package-root parts (thumbnail, custom XML).
  for (const rel of ctx.rootRels.values()) {
    if (rel.external || !KEEP_ROOT.has(last(rel.type))) continue;
    await copy(rel.target);
    wb.extraRelationships.root.push({ type: rel.type, target: rel.target });
  }

  // Sheet-level parts (pivot tables). They are linked only through the sheet's relationships.
  for (const { sheet, rels } of ctx.sheets) {
    for (const rel of rels.values()) {
      if (rel.external || !KEEP_SHEET.has(last(rel.type))) continue;
      await copy(rel.target);
      sheet.extraRels.push({ type: rel.type, target: rel.target.startsWith('xl/') ? `../${rel.target.slice(3)}` : `/${rel.target}` });
    }
  }
}

/** Reader feature: `readXlsx(bytes, { features: [passthrough] })`. */
export const passthrough: ReaderFeature = {
  key: 'passthrough',
  elements: [],
  readSheet(): void {
    /* package-level only */
  },
  readPackage: keep,
};
