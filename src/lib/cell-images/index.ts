/**
 * Images in cells (`excel-forge/cell-images`) — Excel 365 "Place in Cell": the picture is the cell's
 * value, sizes with the cell and sorts/filters with its row.
 *
 *   addCellImage(ws, 'B2', pngBytes, { alt: 'Product photo' });
 *
 * Stored as an Excel rich value (xl/richData + xl/metadata.xml). Excel versions without the feature,
 * and other apps, show #VALUE! in the cell.
 */
import { formatAddress, parseAddress } from '../core/address';
import { InvalidValueError } from '../core/errors';
import type { PackageReadContext, PackageWriteContext, ReaderFeature } from '../core/extensions';
import { isCellError } from '../core/types';
import type { Workbook } from '../core/workbook';
import type { Worksheet } from '../core/worksheet';
import { relsPathFor, resolveTarget } from '../opc/relationships';
import { utf8Encode } from '../platform/bytes';
import { detectImageType } from '../images/index';
import { escapeText } from '../xml/escape';
import { END, OPEN, XmlTokenizer } from '../xml/tokenizer';

export interface CellImage {
  readonly sheet: Worksheet;
  readonly address: string;
  readonly data: Uint8Array;
  readonly alt?: string;
}

const RD_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
const RD2_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
const REL_NS = 'http://schemas.microsoft.com/office/2017/06/relationships';
const RVREL_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const LIMITS = { maxXmlDepth: 64, maxAttributes: 200, maxTextLength: 1 << 24 };
const MIME: Record<string, string> = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif' };

/** Key flags Excel writes for every rich-value workbook. */
const TYPES_XML =
  `${DECL}<rvTypesInfo xmlns="${RD2_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><global><keyFlags>` +
  ['_Self', '_DisplayString', '_Flags', '_Format', '_SubLabel', '_Attribution', '_Icon', '_Display', '_CanonicalPropertyNames', '_ClassificationId']
    .map((k, i) => `<key name="${k}"><flag name="ExcludeFromCalcComparison" value="1"/>${i === 0 ? '<flag name="ExcludeFromFile" value="1"/>' : ''}</key>`)
    .join('') +
  '</keyFlags></global></rvTypesInfo>';

const registry = new WeakMap<Workbook, CellImage[]>();

function list(wb: Workbook): CellImage[] {
  let l = registry.get(wb);
  if (!l) {
    registry.set(wb, (l = []));
    wb.writeHooks.set('cellImages', write);
  }
  return l;
}

/** Put an image (PNG, JPEG or GIF bytes) into a cell as its value. Replaces the cell's value. */
export function addCellImage(sheet: Worksheet, address: string, data: Uint8Array, options: { readonly alt?: string } = {}): CellImage {
  const type = detectImageType(data);
  if (!type || !MIME[type]) throw new InvalidValueError('Images in cells must be PNG, JPEG or GIF');
  const { row, col } = parseAddress(address);
  const ref = formatAddress(row, col);
  const l = list(sheet.workbook).filter((e) => !(e.sheet === sheet && e.address === ref));
  registry.set(sheet.workbook, l);
  const entry: CellImage = options.alt !== undefined ? { sheet, address: ref, data, alt: options.alt } : { sheet, address: ref, data };
  l.push(entry);
  sheet.getCell(ref).value = { error: '#VALUE!' };
  return entry;
}

/** Images placed in cells of a sheet (or of the whole workbook when given a workbook). */
export function getCellImages(target: Worksheet | Workbook): readonly CellImage[] {
  const wb = 'workbook' in target ? target.workbook : target;
  const l = registry.get(wb) ?? [];
  return 'workbook' in target ? l.filter((e) => e.sheet === target) : l;
}

function write(ctx: PackageWriteContext): void {
  // Only cells that still hold the image's #VALUE! placeholder are written.
  const live = (registry.get(ctx.workbook) ?? []).filter((e) => {
    const v = e.sheet.getCell(e.address).value;
    return ctx.workbook.worksheets.includes(e.sheet) && isCellError(v) && v.error === '#VALUE!';
  });
  if (!live.length) return;
  const media = new Map<Uint8Array, number>(); // image bytes → richValueRel index
  let rels = '';
  let relList = '';
  let rvs = '';
  const withAlt = live.some((e) => e.alt !== undefined);
  live.forEach((e, i) => {
    let rel = media.get(e.data);
    if (rel === undefined) {
      const type = detectImageType(e.data) as string;
      const name = ctx.parts.allocate('xl/media/image', `.${type}`);
      ctx.parts.add(name, e.data);
      ctx.contentTypes.addDefault(type, MIME[type] as string);
      rel = media.size;
      media.set(e.data, rel);
      rels += `<Relationship Id="rId${rel + 1}" Type="${R_NS}/image" Target="../media/${name.slice('xl/media/'.length)}"/>`;
      relList += `<rel r:id="rId${rel + 1}"/>`;
    }
    rvs += `<rv s="0"><v>${rel}</v><v>5</v>${withAlt ? `<v>${escapeText(e.alt ?? '')}</v>` : ''}</rv>`;
    (e.sheet.cellVm ??= new Map()).set(e.address, i + 1);
  });
  const add = (name: string, xml: string, type: string, relType: string): void => {
    ctx.parts.add(`xl/richData/${name}`, utf8Encode(xml));
    ctx.contentTypes.addOverride(`xl/richData/${name}`, type);
    ctx.addWorkbookRel(relType, `richData/${name}`);
  };
  add('rdrichvalue.xml', `${DECL}<rvData xmlns="${RD_NS}" count="${live.length}">${rvs}</rvData>`, 'application/vnd.ms-excel.rdrichvalue+xml', `${REL_NS}/rdRichValue`);
  add(
    'rdrichvaluestructure.xml',
    `${DECL}<rvStructures xmlns="${RD_NS}" count="1"><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/>${withAlt ? '<k n="Text" t="s"/>' : ''}</s></rvStructures>`,
    'application/vnd.ms-excel.rdrichvaluestructure+xml',
    `${REL_NS}/rdRichValueStructure`,
  );
  add('rdRichValueTypes.xml', TYPES_XML, 'application/vnd.ms-excel.rdrichvaluetypes+xml', `${REL_NS}/rdRichValueTypes`);
  add('richValueRel.xml', `${DECL}<richValueRels xmlns="${RVREL_NS}" xmlns:r="${R_NS}">${relList}</richValueRels>`, 'application/vnd.ms-excel.richvaluerel+xml', 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel');
  ctx.parts.add('xl/richData/_rels/richValueRel.xml.rels', utf8Encode(`${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`));
  ctx.metadata.richValues = live.length;
}

async function read(ctx: PackageReadContext): Promise<void> {
  const rel = (suffix: string): string | undefined => [...ctx.workbookRels.values()].find((r) => !r.external && r.type.endsWith(suffix))?.target;
  const metaPath = rel('/sheetMetadata');
  const rvPath = rel('/rdRichValue');
  const relPath = rel('/richValueRel');
  const structPath = rel('/rdRichValueStructure');
  if (!metaPath || !rvPath || !relPath || !ctx.sheets.some((s) => s.sheet.cellVm?.size)) return;
  const tokens = async (path: string): Promise<XmlTokenizer> => new XmlTokenizer(await ctx.readText(path), LIMITS);

  // metadata.xml: vm (1-based valueMetadata block) → rich value index.
  let t = await tokens(metaPath);
  const types: string[] = [];
  const rvb: number[] = [];
  const vmToRv: (number | undefined)[] = [];
  let future = '';
  let inValue = false;
  for (let k = t.next(); k !== END; k = t.next()) {
    if (k !== OPEN) {
      if (t.name === 'valueMetadata') inValue = false;
      continue;
    }
    const a = t.attrs;
    if (t.name === 'metadataType') types.push(a['name'] ?? '');
    else if (t.name === 'futureMetadata') future = a['name'] ?? '';
    else if (t.name === 'rvb' && future === 'XLRICHVALUE') rvb.push(Number(a['i']));
    else if (t.name === 'valueMetadata') inValue = !t.selfClosing;
    else if (t.name === 'rc' && inValue) vmToRv.push(types[Number(a['t']) - 1] === 'XLRICHVALUE' ? rvb[Number(a['v'])] : undefined);
  }

  // Structures: position of the image index and alt text among an rv's values.
  const structs: { img: number; alt: number; local: boolean }[] = [];
  if (structPath) {
    t = await tokens(structPath);
    let keys: string[] = [];
    let st = '';
    for (let k = t.next(); k !== END; k = t.next()) {
      if (k !== OPEN) {
        if (t.name === 's') structs.push({ img: keys.indexOf('_rvRel:LocalImageIdentifier'), alt: keys.indexOf('Text'), local: st === '_localImage' });
        continue;
      }
      if (t.name === 's') {
        keys = [];
        st = t.attrs['t'] ?? '';
      } else if (t.name === 'k') keys.push(t.attrs['n'] ?? '');
    }
  }

  // Rich values.
  const values: { s: number; v: string[] }[] = [];
  t = await tokens(rvPath);
  for (let k = t.next(); k !== END; k = t.next()) {
    if (k !== OPEN) continue;
    if (t.name === 'rv') values.push({ s: Number(t.attrs['s'] ?? 0), v: [] });
    else if (t.name === 'v') values[values.length - 1]?.v.push(t.readText());
  }

  // richValueRel.xml → image parts.
  const ids: string[] = [];
  t = await tokens(relPath);
  for (let k = t.next(); k !== END; k = t.next()) if (k === OPEN && t.name === 'rel') ids.push(t.attrs['r:id'] ?? t.attrs['id'] ?? '');
  const targets = new Map<string, string>();
  const relsPath = relsPathFor(relPath);
  if (ctx.has(relsPath)) {
    t = await tokens(relsPath);
    for (let k = t.next(); k !== END; k = t.next()) {
      const a = t.attrs;
      if (k === OPEN && t.name === 'Relationship' && a['Id'] && a['Target'] && a['TargetMode'] !== 'External') targets.set(a['Id'], resolveTarget(relPath, a['Target']));
    }
  }

  const l = list(ctx.workbook);
  const bytes = new Map<string, Uint8Array>();
  for (const { sheet } of ctx.sheets) {
    for (const [address, vm] of sheet.cellVm ?? []) {
      const rvIndex = vmToRv[vm - 1];
      const rv = rvIndex !== undefined ? values[rvIndex] : undefined;
      const st = rv ? (structs[rv.s] ?? { img: 0, alt: -1, local: true }) : undefined;
      if (!rv || !st || !st.local || st.img < 0) continue;
      const path = targets.get(ids[Number(rv.v[st.img])] ?? '');
      if (!path || !ctx.has(path)) continue;
      let data = bytes.get(path);
      if (!data) bytes.set(path, (data = await ctx.readBinary(path)));
      const alt = st.alt >= 0 ? rv.v[st.alt] : undefined;
      l.push(alt ? { sheet, address, data, alt } : { sheet, address, data });
    }
  }
}

/** Reader feature: `readXlsx(bytes, { features: [cellImagesReader] })`. */
export const cellImagesReader: ReaderFeature = {
  key: 'cellImages',
  elements: [],
  readSheet(): void {
    /* package-level only */
  },
  readPackage: read,
};
