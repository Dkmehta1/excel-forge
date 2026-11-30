/**
 * Shapes and text boxes (`excel-forge/shapes`): any DrawingML preset shape (rectangles, rounded
 * rectangles, ellipses, arrows, callouts, stars…) with fill, outline, rotation and formatted text.
 *
 *   addShape(ws, { type: 'roundRect', anchor: { from: 'B2', to: 'E6' }, text: 'Q3 target met', fill: '#70AD47' });
 *   addTextBox(ws, { anchor: 'G2', text: 'Notes\nLine two', size: { width: 240, height: 80 } });
 */
import { InvalidValueError } from '../core/errors';
import type { ReaderFeature } from '../core/extensions';
import type { Worksheet } from '../core/worksheet';
import { toArgb } from '../styles/colors';
import { escapeAttr, escapeText } from '../xml/escape';
import { CLOSE, END, OPEN, XmlTokenizer } from '../xml/tokenizer';
import { EMU_PER_PX, addDrawingObject, checkAnchor, drawingObjects } from '../drawings/index';
import type { DrawingAnchor, DrawingObject } from '../drawings/index';

/** Common DrawingML presets; any other `ST_ShapeType` name is accepted too. */
export type ShapeType =
  | 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'rtTriangle' | 'diamond' | 'parallelogram' | 'trapezoid'
  | 'pentagon' | 'hexagon' | 'octagon' | 'star5' | 'star6' | 'heart' | 'cloud' | 'sun' | 'moon' | 'smileyFace'
  | 'rightArrow' | 'leftArrow' | 'upArrow' | 'downArrow' | 'leftRightArrow' | 'chevron' | 'homePlate'
  | 'wedgeRectCallout' | 'wedgeRoundRectCallout' | 'wedgeEllipseCallout' | 'cloudCallout'
  | 'flowChartProcess' | 'flowChartDecision' | 'flowChartTerminator' | 'flowChartDocument' | 'can' | 'cube' | 'line'
  | (string & {});

export interface ShapeFont {
  readonly name?: string;
  /** Points (default 11). */
  readonly size?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly color?: string;
}

export interface ShapeOptions {
  readonly anchor: DrawingAnchor;
  /** Pixels, for one-cell / absolute anchors (default 192 × 96). */
  readonly size?: { readonly width: number; readonly height: number };
  /** Preset geometry (default "rect"). */
  readonly type?: ShapeType;
  /** Text; "\n" starts a new paragraph. */
  readonly text?: string;
  /** "#RRGGBB" fill, or "none". */
  readonly fill?: string;
  /** Outline; false = none. */
  readonly line?: { readonly color?: string; readonly width?: number; readonly dash?: 'solid' | 'dash' | 'sysDot' | 'lgDash' } | false;
  readonly font?: ShapeFont;
  readonly align?: 'left' | 'center' | 'right';
  readonly verticalAlign?: 'top' | 'middle' | 'bottom';
  /** Clockwise rotation in degrees. */
  readonly rotation?: number;
  readonly name?: string;
  /** Text box (no geometry styling by default, text anchored top-left). */
  readonly textBox?: boolean;
}

const ALIGN = { left: 'l', center: 'ctr', right: 'r' } as const;
const VALIGN = { top: 't', middle: 'ctr', bottom: 'b' } as const;
const rgb = (c: string): string => toArgb(c).slice(2);
const solid = (c: string): string => `<a:solidFill><a:srgbClr val="${rgb(c)}"/></a:solidFill>`;

export function shapeXml(o: ShapeOptions, id: number): string {
  const box = !!o.textBox;
  const fill = o.fill ?? (box ? '#FFFFFF' : '#4472C4');
  const line = o.line === false ? undefined : { color: box ? '#7F7F7F' : '#2F528F', width: box ? 0.75 : 1, ...o.line };
  const font = { size: 11, color: box ? '#000000' : '#FFFFFF', ...o.font };
  const rot = o.rotation ? ` rot="${Math.round(o.rotation * 60000)}"` : '';
  const spPr =
    `<xdr:spPr><a:xfrm${rot}><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="${escapeAttr(o.type ?? 'rect')}"><a:avLst/></a:prstGeom>` +
    `${fill === 'none' ? '<a:noFill/>' : solid(fill)}` +
    `${line ? `<a:ln w="${Math.round(line.width * 12700)}">${solid(line.color)}${line.dash && line.dash !== 'solid' ? `<a:prstDash val="${line.dash}"/>` : ''}</a:ln>` : '<a:ln><a:noFill/></a:ln>'}</xdr:spPr>`;
  const rPr =
    `<a:rPr lang="en-US" sz="${Math.round(font.size * 100)}"${font.bold ? ' b="1"' : ''}${font.italic ? ' i="1"' : ''}${font.underline ? ' u="sng"' : ''}>` +
    `${solid(font.color)}${font.name ? `<a:latin typeface="${escapeAttr(font.name)}"/><a:cs typeface="${escapeAttr(font.name)}"/>` : ''}</a:rPr>`;
  const algn = ALIGN[o.align ?? (box ? 'left' : 'center')];
  const paras = (o.text ?? '').split('\n').map((t) => `<a:p><a:pPr algn="${algn}"/>${t ? `<a:r>${rPr}<a:t>${escapeText(t)}</a:t></a:r>` : `<a:endParaRPr lang="en-US" sz="${Math.round(font.size * 100)}"/>`}</a:p>`).join('');
  const body = `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" rtlCol="0" anchor="${VALIGN[o.verticalAlign ?? (box ? 'top' : 'middle')]}"/><a:lstStyle/>${paras}</xdr:txBody>`;
  const name = escapeAttr(o.name ?? `${box ? 'TextBox' : 'Shape'} ${id - 1}`);
  return `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr${box ? ' txBox="1"' : ''}/></xdr:nvSpPr>${spPr}${body}</xdr:sp>`;
}

function shapeObject(o: ShapeOptions): DrawingObject {
  return {
    anchor: o.anchor,
    size: o.size ?? { width: 192, height: 96 },
    payload: { kind: 'shape', shape: o } as { kind: string },
    render: (ctx) => shapeXml(o, ctx.shapeId),
  };
}

/** Add a preset shape with optional text. */
export function addShape(sheet: Worksheet, options: ShapeOptions): ShapeOptions {
  checkAnchor(options.anchor);
  if (options.type !== undefined && !/^[A-Za-z][A-Za-z0-9]*$/.test(options.type)) throw new InvalidValueError(`Invalid shape type "${options.type}"`);
  addDrawingObject(sheet, shapeObject(options));
  return options;
}

/** Add a text box. */
export function addTextBox(sheet: Worksheet, options: Omit<ShapeOptions, 'textBox'>): ShapeOptions {
  return addShape(sheet, { ...options, textBox: true });
}

export function getShapes(sheet: Worksheet): readonly ShapeOptions[] {
  const out: ShapeOptions[] = [];
  for (const o of drawingObjects(sheet)) if (o.payload.kind === 'shape') out.push((o.payload as unknown as { shape: ShapeOptions }).shape);
  return out;
}

const colName = (col: number): string => {
  let s = '';
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};

/** Reader feature: shapes and text boxes from the sheet drawing (`readXlsx(bytes, { features: [shapesReader] })`). */
export const shapesReader: ReaderFeature = {
  key: 'shapes',
  elements: ['drawing'],
  readSheet(ctx): void {
    const id = ctx.xml.attrs['r:id'] ?? ctx.xml.attrs['id'];
    const rel = id !== undefined ? ctx.rels.get(id) : undefined;
    if (!rel || rel.external) return;
    ctx.defer(async () => {
      const t = new XmlTokenizer(await ctx.readPart(rel.target), { maxXmlDepth: 128, maxAttributes: 200, maxTextLength: 1 << 24 });
      let from: string | undefined;
      let to: string | undefined;
      let ext: { width: number; height: number } | undefined;
      let mark: 'from' | 'to' | undefined;
      let col = 0;
      let sp: { o: Record<string, unknown>; paras: string[]; font: Record<string, unknown>; where: string } | undefined;
      let fallback = 0; // mc:Fallback content (e.g. the placeholder box of a chartEx) is not a real shape
      for (let k = t.next(); k !== END; k = t.next()) {
        const n = t.name;
        const a = t.attrs;
        if (k === CLOSE) {
          if (n === 'Fallback') fallback--;
          if (n === 'from' || n === 'to') mark = undefined;
          else if (n === 'sp' && sp) {
            const o = sp.o;
            if (sp.paras.some(Boolean)) o['text'] = sp.paras.join('\n');
            if (Object.keys(sp.font).length) o['font'] = sp.font;
            o['anchor'] = from && to ? { from, to } : (from ?? 'A1');
            if (ext && !to) o['size'] = ext;
            addDrawingObject(ctx.sheet, shapeObject(o as unknown as ShapeOptions));
            sp = undefined;
          } else if (sp && (n === 'spPr' || n === 'rPr')) sp.where = '';
          else if (sp && n === 'ln' && sp.where === 'spPr.ln') sp.where = 'spPr';
          continue;
        }
        if (k !== OPEN) continue;
        if (n === 'Fallback' && !t.selfClosing) fallback++;
        if (fallback) continue;
        if (n === 'twoCellAnchor' || n === 'oneCellAnchor' || n === 'absoluteAnchor') from = to = ext = undefined;
        else if (n === 'from' || n === 'to') mark = n;
        else if (mark && n === 'col') col = Number(t.readText());
        else if (mark && n === 'row') {
          const ref = `${colName(col)}${Number(t.readText()) + 1}`;
          if (mark === 'from') from = ref;
          else to = ref;
        } else if (n === 'ext' && !sp && a['cx']) ext = { width: Math.round(Number(a['cx']) / EMU_PER_PX), height: Math.round(Number(a['cy']) / EMU_PER_PX) };
        else if (n === 'sp') sp = { o: {}, paras: [], font: {}, where: '' };
        else if (!sp) continue;
        else if (n === 'cNvPr' && a['name']) sp.o['name'] = a['name'];
        else if (n === 'cNvSpPr' && (a['txBox'] === '1' || a['txBox'] === 'true')) sp.o['textBox'] = true;
        else if (n === 'xfrm' && a['rot']) sp.o['rotation'] = Number(a['rot']) / 60000;
        else if (n === 'prstGeom' && a['prst']) sp.o['type'] = a['prst'];
        else if (n === 'spPr') sp.where = t.selfClosing ? '' : 'spPr';
        else if (n === 'ln' && sp.where === 'spPr') {
          if (!t.selfClosing) sp.where = 'spPr.ln';
          sp.o['line'] = a['w'] ? { width: Number(a['w']) / 12700 } : {};
        } else if (n === 'noFill' && sp.where === 'spPr.ln') sp.o['line'] = false;
        else if (n === 'noFill' && sp.where === 'spPr') sp.o['fill'] = 'none';
        else if (n === 'prstDash' && sp.where === 'spPr.ln' && sp.o['line']) (sp.o['line'] as Record<string, unknown>)['dash'] = a['val'];
        else if (n === 'srgbClr' && a['val']) {
          const c = `#${a['val'].toUpperCase()}`;
          if (sp.where === 'spPr') sp.o['fill'] = c;
          else if (sp.where === 'spPr.ln' && sp.o['line']) (sp.o['line'] as Record<string, unknown>)['color'] = c;
          else if (sp.where === 'rPr') sp.font['color'] = c;
        } else if (n === 'bodyPr' && a['anchor']) sp.o['verticalAlign'] = a['anchor'] === 't' ? 'top' : a['anchor'] === 'b' ? 'bottom' : 'middle';
        else if (n === 'p') sp.paras.push('');
        else if (n === 'pPr' && a['algn']) sp.o['align'] = a['algn'] === 'l' ? 'left' : a['algn'] === 'r' ? 'right' : 'center';
        else if (n === 'rPr' && !t.selfClosing) {
          sp.where = 'rPr';
          if (a['sz']) sp.font['size'] = Number(a['sz']) / 100;
          if (a['b'] === '1') sp.font['bold'] = true;
          if (a['i'] === '1') sp.font['italic'] = true;
          if (a['u'] && a['u'] !== 'none') sp.font['underline'] = true;
        } else if (n === 'latin' && sp.where === 'rPr' && a['typeface']) sp.font['name'] = a['typeface'];
        else if (n === 't' && !t.selfClosing) sp.paras[sp.paras.length - 1] += t.readText();
      }
    });
  },
};
