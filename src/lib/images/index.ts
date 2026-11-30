/**
 * Images (`excel-forge/images`): PNG, JPEG and GIF pictures anchored to a cell (exact pixel size),
 * stretched between two cells, or placed at an absolute position; alt text; read back with
 * `imagesReader`. Identical image bytes are stored once per file.
 */
import { InvalidValueError } from '../core/errors';
import type { ReaderFeature } from '../core/extensions';
import type { Worksheet } from '../core/worksheet';
import type { PartRegistry } from '../opc/part-names';
import { R_NS, relsPathFor, resolveTarget } from '../opc/relationships';
import { escapeAttr } from '../xml/escape';
import { END, OPEN, XmlTokenizer, forEachChild } from '../xml/tokenizer';
import { EMU_PER_PX, addDrawingObject, checkAnchor, drawingObjects } from '../drawings/index';
import type { CellPoint, DrawingAnchor, DrawingObject } from '../drawings/index';

export type { CellPoint } from '../drawings/index';

export type ImageType = 'png' | 'jpeg' | 'gif' | 'svg';

export type ImageAnchor = DrawingAnchor;

export interface ImageOptions {
  readonly data: Uint8Array;
  /** For SVG: PNG/JPEG shown by Excel versions without SVG support (required for SVG). */
  readonly fallback?: Uint8Array;
  /** Detected from the bytes when omitted. */
  readonly type?: ImageType;
  readonly anchor: ImageAnchor;
  /** Display size in pixels (default: natural size × `scale`). Ignored for two-cell anchors. */
  readonly size?: { readonly width: number; readonly height: number };
  readonly scale?: number;
  readonly name?: string;
  /** Alt text for screen readers. */
  readonly description?: string;
}

export interface SheetImage {
  readonly data: Uint8Array;
  readonly type: ImageType;
  readonly fallback?: Uint8Array;
  readonly anchor: ImageAnchor;
  readonly size?: { readonly width: number; readonly height: number };
  readonly name?: string;
  readonly description?: string;
}

const EMU = EMU_PER_PX;
const MIME: Record<ImageType, string> = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml' };
const EXT: Record<ImageType, string> = { png: 'png', jpeg: 'jpeg', gif: 'gif', svg: 'svg' };
const SVG_EXT_URI = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
const ASVG_NS = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';

/** Image type from magic bytes. */
export function detectImageType(b: Uint8Array): ImageType | undefined {
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'png';
  if (b[0] === 0xff && b[1] === 0xd8) return 'jpeg';
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return 'gif';
  const head = new TextDecoder().decode(b.subarray(0, 512)).trimStart().toLowerCase();
  if (head.startsWith('<svg') || (head.startsWith('<?xml') && head.includes('<svg'))) return 'svg';
  return undefined;
}

/** Natural pixel size read from the image header (PNG IHDR, GIF screen, JPEG SOFn). */
export function imageSize(b: Uint8Array, type: ImageType): { width: number; height: number } | undefined {
  const be16 = (i: number): number => ((b[i] as number) << 8) | (b[i + 1] as number);
  if (type === 'png' && b.length >= 24) {
    const w = ((b[16] as number) << 24) | ((b[17] as number) << 16) | ((b[18] as number) << 8) | (b[19] as number);
    const h = ((b[20] as number) << 24) | ((b[21] as number) << 16) | ((b[22] as number) << 8) | (b[23] as number);
    return { width: w >>> 0, height: h >>> 0 };
  }
  if (type === 'gif' && b.length >= 10) return { width: (b[6] as number) | ((b[7] as number) << 8), height: (b[8] as number) | ((b[9] as number) << 8) };
  if (type === 'svg') {
    // width/height attributes in px (or unitless) on the root element, else the viewBox.
    const head = new TextDecoder().decode(b.subarray(0, 2048));
    const root = head.slice(head.indexOf('<svg'), head.indexOf('>', head.indexOf('<svg')) + 1);
    const num = (name: string): number | undefined => {
      const m = new RegExp(`\\s${name}=["']([0-9.]+)(px)?["']`).exec(root);
      return m ? Math.round(Number(m[1])) : undefined;
    };
    const vb = /viewBox=["'][-0-9.]+[\s,]+[-0-9.]+[\s,]+([0-9.]+)[\s,]+([0-9.]+)["']/.exec(root);
    const w = num('width') ?? (vb ? Math.round(Number(vb[1])) : undefined);
    const h = num('height') ?? (vb ? Math.round(Number(vb[2])) : undefined);
    return w && h ? { width: w, height: h } : undefined;
  }
  if (type === 'jpeg') {
    let i = 2;
    while (i + 9 < b.length) {
      if (b[i] !== 0xff) return undefined;
      const marker = b[i + 1] as number;
      if (marker === 0xd8 || (marker >= 0xd0 && marker <= 0xd7) || marker === 0x01) {
        i += 2;
        continue;
      }
      const len = be16(i + 2);
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
        return { width: be16(i + 7), height: be16(i + 5) };
      }
      i += 2 + len;
    }
  }
  return undefined;
}

const mediaByWrite = new WeakMap<PartRegistry, Map<Uint8Array, string>>();

/** Drawing object for an image (also used by the reader so read images write back). */
function imageObject(img: SheetImage): DrawingObject {
  return {
    anchor: img.anchor,
    size: img.size ?? { width: 100, height: 100 },
    payload: { kind: 'image', image: img } as { kind: string },
    render(ctx): string {
      let media = mediaByWrite.get(ctx.parts);
      if (!media) {
        media = new Map();
        mediaByWrite.set(ctx.parts, media);
      }
      const store = (data: Uint8Array, type: ImageType): string => {
        let target = (media as Map<Uint8Array, string>).get(data);
        if (!target) {
          target = ctx.parts.allocate('xl/media/image', `.${EXT[type]}`);
          ctx.parts.add(target, data);
          ctx.contentTypes.addDefault(EXT[type], MIME[type]);
          (media as Map<Uint8Array, string>).set(data, target);
        }
        return ctx.addRel(`${R_NS}/image`, `../media/${target.slice('xl/media/'.length)}`);
      };
      const isSvg = img.type === 'svg' && img.fallback;
      const rid = isSvg ? store(img.fallback as Uint8Array, detectImageType(img.fallback as Uint8Array) ?? 'png') : store(img.data, img.type);
      const svgExt = isSvg ? `<a:extLst><a:ext uri="${SVG_EXT_URI}"><asvg:svgBlip xmlns:asvg="${ASVG_NS}" r:embed="${store(img.data, 'svg')}"/></a:ext></a:extLst>` : '';
      const w = Math.round((img.size?.width ?? 100) * EMU);
      const h = Math.round((img.size?.height ?? 100) * EMU);
      return (
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${ctx.shapeId}" name="${escapeAttr(img.name ?? `Picture ${ctx.shapeId - 1}`)}"${img.description ? ` descr="${escapeAttr(img.description)}"` : ''}/>` +
        '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
        `<xdr:blipFill><a:blip xmlns:r="${R_NS}" r:embed="${rid}">${svgExt}</a:blip><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
        `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`
      );
    },
  };
}

/** Insert an image. Returns the stored image (with its resolved type and size). */
export function addImage(sheet: Worksheet, options: ImageOptions): SheetImage {
  const type = options.type ?? detectImageType(options.data);
  if (!type) throw new InvalidValueError('Unsupported image: expected PNG, JPEG, GIF or SVG bytes');
  if (type === 'svg' && (!options.fallback || detectImageType(options.fallback) === 'svg' || !detectImageType(options.fallback))) {
    throw new InvalidValueError('SVG images need a PNG/JPEG/GIF fallback (options.fallback) for Excel versions without SVG support');
  }
  const natural = imageSize(options.data, type);
  const scale = options.scale ?? 1;
  const size = options.size ?? (natural ? { width: Math.round(natural.width * scale), height: Math.round(natural.height * scale) } : undefined);
  checkAnchor(options.anchor);
  const img: SheetImage = {
    data: options.data,
    type,
    anchor: options.anchor,
    ...(options.fallback && type === 'svg' ? { fallback: options.fallback } : {}),
    ...(size ? { size } : {}),
    ...(options.name ? { name: options.name } : {}),
    ...(options.description ? { description: options.description } : {}),
  };
  addDrawingObject(sheet, imageObject(img));
  return img;
}

export function getImages(sheet: Worksheet): readonly SheetImage[] {
  const out: SheetImage[] = [];
  for (const o of drawingObjects(sheet)) if (o.payload.kind === 'image') out.push((o.payload as unknown as { image: SheetImage }).image);
  return out;
}
function cellName(col: number, row: number): string {
  let s = '';
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return `${s}${row + 1}`;
}

/** Reader feature: `readXlsx(bytes, { features: [imagesReader] })`. */
export const imagesReader: ReaderFeature = {
  key: 'images',
  elements: ['drawing'],
  readSheet(ctx): void {
    const id = ctx.xml.attrs['r:id'] ?? ctx.xml.attrs['id'];
    const rel = id !== undefined ? ctx.rels.get(id) : undefined;
    if (!rel || rel.external) return;
    const drawingPath = rel.target;
    ctx.defer(async () => {
      const limits = { maxXmlDepth: 64, maxAttributes: 200, maxTextLength: 1 << 24 };
      const embeds = new Map<string, string>();
      const relsPath = relsPathFor(drawingPath);
      try {
        const rt = new XmlTokenizer(await ctx.readPart(relsPath), limits);
        for (let t = rt.next(); t !== END; t = rt.next()) {
          const a = rt.attrs;
          if (t === OPEN && rt.name === 'Relationship' && a['Id'] && a['Target'] && a['TargetMode'] !== 'External') embeds.set(a['Id'], resolveTarget(drawingPath, a['Target']));
        }
      } catch {
        return; // drawing without relationships: nothing to read
      }
      const tok = new XmlTokenizer(await ctx.readPart(drawingPath), limits);
      for (let t = tok.next(); t !== END; t = tok.next()) {
        if (t !== OPEN || (tok.name !== 'oneCellAnchor' && tok.name !== 'twoCellAnchor' && tok.name !== 'absoluteAnchor')) continue;
        const kind = tok.name;
        const marks: Record<string, { col: number; row: number; dx: number; dy: number }> = {};
        let ext: { cx: number; cy: number } | undefined;
        let pos: { x: number; y: number } | undefined;
        let embed: string | undefined;
        let svgEmbed: string | undefined;
        let name: string | undefined;
        let descr: string | undefined;
        const walk = (): void =>
          forEachChild(tok, (n) => {
            const a = tok.attrs;
            if (n === 'from' || n === 'to') {
              const m = { col: 0, row: 0, dx: 0, dy: 0 };
              forEachChild(tok, (k) => {
                const v = Number(tok.readText());
                if (k === 'col') m.col = v;
                else if (k === 'row') m.row = v;
                else if (k === 'colOff') m.dx = v;
                else if (k === 'rowOff') m.dy = v;
              });
              marks[n] = m;
            } else if (n === 'ext' && a['cx'] !== undefined) {
              if (!ext) ext = { cx: Number(a['cx']), cy: Number(a['cy']) };
            } else if (n === 'pos') pos = { x: Number(a['x']), y: Number(a['y']) };
            else if (n === 'cNvPr') {
              name = a['name'];
              descr = a['descr'];
            } else if (n === 'blip') {
              embed = a['r:embed'] ?? a['embed'];
              if (!tok.selfClosing) walk();
            } else if (n === 'svgBlip') svgEmbed = a['r:embed'] ?? a['embed'];
            else if (!tok.selfClosing) walk();
          });
        walk();
        const target = embed !== undefined ? embeds.get(embed) : undefined;
        if (!target) continue;
        let data = await ctx.readBinary(target);
        let fallback: Uint8Array | undefined;
        const svgTarget = svgEmbed !== undefined ? embeds.get(svgEmbed) : undefined;
        if (svgTarget) {
          fallback = data;
          data = await ctx.readBinary(svgTarget);
        }
        const type = detectImageType(data);
        if (!type) continue;
        const px = (emu: number): number => Math.round(emu / EMU);
        const pt = (m: { col: number; row: number; dx: number; dy: number }): CellPoint => ({
          cell: cellName(m.col, m.row),
          ...(m.dx ? { offsetX: px(m.dx) } : {}),
          ...(m.dy ? { offsetY: px(m.dy) } : {}),
        });
        let anchor: ImageAnchor;
        if (kind === 'absoluteAnchor' && pos) anchor = { x: px(pos.x), y: px(pos.y) };
        else if (kind === 'twoCellAnchor' && marks['from'] && marks['to']) anchor = { from: pt(marks['from']), to: pt(marks['to']) };
        else if (marks['from']) {
          const f = pt(marks['from']);
          anchor = f.offsetX || f.offsetY ? { from: f } : f.cell;
        } else continue;
        const e = ext;
        addDrawingObject(ctx.sheet, imageObject({
          data,
          type,
          ...(fallback && type === 'svg' ? { fallback } : {}),
          anchor,
          ...(e ? { size: { width: px(e.cx), height: px(e.cy) } } : {}),
          ...(name ? { name } : {}),
          ...(descr ? { description: descr } : {}),
        }));
      }
    });
  },
};
