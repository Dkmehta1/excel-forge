/**
 * Shared DrawingML layer. A worksheet has at most one drawing part; images and charts both add
 * objects to it. Each object brings its own `render` function, so importing images does not pull
 * in chart code and vice versa.
 */
import { parseAddress } from '../core/address';
import type { FeatureHandler } from '../core/extensions';
import type { Worksheet } from '../core/worksheet';
import type { ContentTypes } from '../opc/content-types';
import type { PartRegistry } from '../opc/part-names';
import { R_NS, relsPathFor } from '../opc/relationships';
import { utf8Encode } from '../platform/bytes';
import { XML_DECLARATION } from '../xml/writer';

export const EMU_PER_PX = 9525;
export const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
export const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

export interface CellPoint {
  /** e.g. "B2" */
  readonly cell: string;
  /** Offset inside the cell, in pixels. */
  readonly offsetX?: number;
  readonly offsetY?: number;
}

export type DrawingAnchor =
  /** Top-left at a cell; size from the object's size. */
  | string
  | { readonly from: string | CellPoint; readonly to?: string | CellPoint }
  /** Absolute position in pixels from the sheet's top-left corner. */
  | { readonly x: number; readonly y: number };

export interface RenderContext {
  /** Relationship from the drawing part to another part; returns its id. */
  addRel(type: string, target: string): string;
  readonly parts: PartRegistry;
  readonly contentTypes: ContentTypes;
  readonly workbookSheet: Worksheet;
  /** Unique shape id inside the drawing. */
  readonly shapeId: number;
}

export interface DrawingObject {
  readonly anchor: DrawingAnchor;
  /** Size in pixels (used by one-cell and absolute anchors). */
  readonly size: { readonly width: number; readonly height: number };
  /** The anchored element: <xdr:pic>…, <xdr:graphicFrame>… */
  render(ctx: RenderContext): string;
  /** Payload for getters (images / charts). */
  readonly payload: { readonly kind: string };
}

function point(p: string | CellPoint): { col: number; row: number; dx: number; dy: number } {
  const cp = typeof p === 'string' ? { cell: p } : p;
  const { row, col } = parseAddress(cp.cell);
  return { col: col - 1, row: row - 1, dx: Math.round((cp.offsetX ?? 0) * EMU_PER_PX), dy: Math.round((cp.offsetY ?? 0) * EMU_PER_PX) };
}

function marker(tag: string, p: ReturnType<typeof point>): string {
  return `<xdr:${tag}><xdr:col>${p.col}</xdr:col><xdr:colOff>${p.dx}</xdr:colOff><xdr:row>${p.row}</xdr:row><xdr:rowOff>${p.dy}</xdr:rowOff></xdr:${tag}>`;
}

/** Wrap rendered content in the right anchor element. */
export function anchorXml(anchor: DrawingAnchor, size: DrawingObject['size'], inner: string): string {
  const w = Math.round(size.width * EMU_PER_PX);
  const h = Math.round(size.height * EMU_PER_PX);
  if (typeof anchor === 'object' && 'x' in anchor) {
    return `<xdr:absoluteAnchor><xdr:pos x="${Math.round(anchor.x * EMU_PER_PX)}" y="${Math.round(anchor.y * EMU_PER_PX)}"/><xdr:ext cx="${w}" cy="${h}"/>${inner}<xdr:clientData/></xdr:absoluteAnchor>`;
  }
  if (typeof anchor === 'object' && anchor.to !== undefined) {
    return `<xdr:twoCellAnchor editAs="oneCell">${marker('from', point(anchor.from))}${marker('to', point(anchor.to))}${inner}<xdr:clientData/></xdr:twoCellAnchor>`;
  }
  const from = point(typeof anchor === 'string' ? anchor : anchor.from);
  return `<xdr:oneCellAnchor>${marker('from', from)}<xdr:ext cx="${w}" cy="${h}"/>${inner}<xdr:clientData/></xdr:oneCellAnchor>`;
}

export function checkAnchor(anchor: DrawingAnchor): void {
  if (typeof anchor === 'string') parseAddress(anchor);
  else if ('from' in anchor) {
    parseAddress(typeof anchor.from === 'string' ? anchor.from : anchor.from.cell);
    if (anchor.to !== undefined) parseAddress(typeof anchor.to === 'string' ? anchor.to : anchor.to.cell);
  }
}

export const drawingHandler: FeatureHandler<DrawingObject[]> = {
  key: 'drawing',
  slot: 'drawing',
  create: (): DrawingObject[] => [],
  isEmpty: (d: DrawingObject[]): boolean => d.length === 0,
  writeSheet(ctx, objects: DrawingObject[]): void {
    const part = ctx.parts.allocate('xl/drawings/drawing', '.xml');
    const n = part.slice('xl/drawings/drawing'.length, -4);
    let rels = '';
    let nextRel = 1;
    let anchors = '';
    objects.forEach((o, i) => {
      const inner = o.render({
        addRel: (type, target) => {
          const id = `rId${nextRel++}`;
          rels += `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
          return id;
        },
        parts: ctx.parts,
        contentTypes: ctx.contentTypes,
        workbookSheet: ctx.sheet,
        shapeId: i + 2,
      });
      anchors += anchorXml(o.anchor, o.size, inner);
    });
    ctx.parts.add(part, utf8Encode(`${XML_DECLARATION}<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${A_NS}">${anchors}</xdr:wsDr>`));
    if (rels) ctx.parts.add(relsPathFor(part), utf8Encode(`${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`));
    ctx.contentTypes.addOverride(part, 'application/vnd.openxmlformats-officedocument.drawing+xml');
    const id = ctx.rels.add(`${R_NS}/drawing`, `../drawings/drawing${n}.xml`);
    ctx.xml.raw(`<drawing r:id="${id}"/>`);
  },
};

export function addDrawingObject(sheet: Worksheet, object: DrawingObject): void {
  sheet.extension(drawingHandler).push(object);
}

export function drawingObjects(sheet: Worksheet): readonly DrawingObject[] {
  return sheet.extension(drawingHandler);
}
