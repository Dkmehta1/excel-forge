/** `xl/styles.xml` parser → style ids in the workbook's pool (one per cellXfs entry). */
import { BUILTIN_NUMFMTS, isBuiltinDateId, isDateFormat } from '../styles/builtin-numfmts';
import type { StylePool } from '../styles/intern';
import type {
  Alignment, Border, BorderSide, BorderStyle, Color, Fill, Font, GradientStop, PatternType, Protection, Style,
} from '../styles/model';
import { END, OPEN, XmlTokenizer, forEachChild } from '../xml/tokenizer';
import type { TokenizerLimits, XmlAttrs } from '../xml/tokenizer';
import { parseBool, parseIntOr, parseNumberOr, parseOptionalNumber } from '../xml/values';

export interface ParsedStyles {
  /** cellXfs index in the file → style id in our pool. */
  readonly xfToId: readonly number[];
  /** cellXfs index → true when its number format is a date/time format. */
  readonly xfIsDate: readonly boolean[];
  /** dxfs in file order (differential formats used by conditional formatting). */
  readonly dxfs: readonly Style[];
}

type Mutable<T> = { -readonly [K in keyof T]: T[K] };

export function parseColor(a: XmlAttrs): Color | undefined {
  const rgb = a['rgb'];
  if (rgb && /^[0-9A-Fa-f]{6}([0-9A-Fa-f]{2})?$/.test(rgb)) return `#${rgb.toUpperCase()}`;
  const theme = a['theme'];
  if (theme !== undefined) {
    const tint = parseOptionalNumber(a['tint']);
    return tint ? { theme: parseIntOr(theme, 0), tint } : { theme: parseIntOr(theme, 0) };
  }
  const indexed = a['indexed'];
  if (indexed !== undefined) return { indexed: parseIntOr(indexed, 64) };
  return undefined;
}

/** CT_Font / CT_RPrElt children (shared with rich text runs). */
export function parseFont(tok: XmlTokenizer): Font {
  const f: Mutable<Font> = {};
  forEachChild(tok, (name) => {
    const a = tok.attrs;
    const on = parseBool(a['val'], true);
    switch (name) {
      case 'b': if (on) f.bold = true; break;
      case 'i': if (on) f.italic = true; break;
      case 'strike': if (on) f.strike = true; break;
      case 'outline': if (on) f.outline = true; break;
      case 'shadow': if (on) f.shadow = true; break;
      case 'u': {
        const v = a['val'] ?? 'single';
        if (v !== 'none') f.underline = v === 'double' || v === 'singleAccounting' || v === 'doubleAccounting' ? v : 'single';
        break;
      }
      case 'vertAlign':
        if (a['val'] === 'superscript' || a['val'] === 'subscript') f.vertAlign = a['val'];
        break;
      case 'sz': f.size = parseNumberOr(a['val'], 11); break;
      case 'color': { const c = parseColor(a); if (c !== undefined) f.color = c; break; }
      case 'name':
      case 'rFont':
        if (a['val'] !== undefined) f.name = a['val'];
        break;
      case 'family': f.family = parseIntOr(a['val'], 2); break;
      case 'scheme':
        if (a['val'] === 'major' || a['val'] === 'minor') f.scheme = a['val'];
        break;
    }
  });
  return f;
}

function parseFill(tok: XmlTokenizer): Fill | undefined {
  let fill: Fill | undefined;
  forEachChild(tok, (name) => {
    if (name === 'patternFill') {
      const pattern = (tok.attrs['patternType'] ?? 'none') as PatternType;
      let fg: Color | undefined;
      let bg: Color | undefined;
      forEachChild(tok, (child) => {
        if (child === 'fgColor') fg = parseColor(tok.attrs);
        else if (child === 'bgColor') bg = parseColor(tok.attrs);
      });
      if (pattern === 'none') return;
      if (pattern === 'solid' && fg !== undefined) fill = { type: 'solid', color: fg };
      else {
        const p: Mutable<Fill & { type: 'pattern' }> = { type: 'pattern', pattern };
        if (fg !== undefined) p.fgColor = fg;
        if (bg !== undefined) p.bgColor = bg;
        fill = p;
      }
    } else if (name === 'gradientFill') {
      const a = tok.attrs;
      const g: Mutable<Fill & { type: 'gradient' }> = { type: 'gradient', stops: [] };
      if (a['type'] === 'path') {
        g.gradient = 'path';
        for (const k of ['left', 'right', 'top', 'bottom'] as const) {
          const v = parseOptionalNumber(a[k]);
          if (v !== undefined) g[k] = v;
        }
      } else {
        const degree = parseOptionalNumber(a['degree']);
        if (degree) g.degree = degree;
      }
      const stops: GradientStop[] = [];
      forEachChild(tok, (child) => {
        if (child !== 'stop') return;
        const position = parseNumberOr(tok.attrs['position'], 0);
        let color: Color | undefined;
        forEachChild(tok, (c) => {
          if (c === 'color') color = parseColor(tok.attrs);
        });
        if (color !== undefined) stops.push({ position, color });
      });
      g.stops = stops;
      fill = g;
    }
  });
  return fill;
}

function parseBorder(tok: XmlTokenizer): Border | undefined {
  const b: Mutable<Border> = {};
  if (parseBool(tok.attrs['diagonalUp'])) b.diagonalUp = true;
  if (parseBool(tok.attrs['diagonalDown'])) b.diagonalDown = true;
  forEachChild(tok, (name) => {
    if (name !== 'left' && name !== 'right' && name !== 'top' && name !== 'bottom' && name !== 'diagonal') {
      if (name !== 'start' && name !== 'end') return;
    }
    const style = tok.attrs['style'] as BorderStyle | undefined;
    let color: Color | undefined;
    forEachChild(tok, (c) => {
      if (c === 'color') color = parseColor(tok.attrs);
    });
    if (!style || (style as string) === 'none') return;
    const side: BorderSide = color !== undefined ? { style, color } : { style };
    const key = name === 'start' ? 'left' : name === 'end' ? 'right' : name;
    b[key] = side;
  });
  return Object.keys(b).length ? b : undefined;
}

function parseAlignment(a: XmlAttrs): Alignment {
  const out: Mutable<Alignment> = {};
  if (a['horizontal']) out.horizontal = a['horizontal'] as NonNullable<Alignment['horizontal']>;
  if (a['vertical']) out.vertical = a['vertical'] as NonNullable<Alignment['vertical']>;
  if (parseBool(a['wrapText'])) out.wrapText = true;
  if (parseBool(a['shrinkToFit'])) out.shrinkToFit = true;
  const indent = parseIntOr(a['indent'], 0);
  if (indent) out.indent = indent;
  const rot = parseIntOr(a['textRotation'], 0);
  if (rot) out.textRotation = rot;
  const ro = a['readingOrder'];
  if (ro === '1') out.readingOrder = 'ltr';
  else if (ro === '2') out.readingOrder = 'rtl';
  return out;
}

function parseProtection(a: XmlAttrs): Protection {
  const out: Mutable<Protection> = {};
  if (a['locked'] !== undefined && !parseBool(a['locked'], true)) out.locked = false;
  if (parseBool(a['hidden'])) out.hidden = true;
  return out;
}

export function parseStyles(text: string, limits: TokenizerLimits, pool: StylePool): ParsedStyles {
  const tok = new XmlTokenizer(text, limits);
  const numFmts = new Map<number, string>();
  const fonts: Font[] = [];
  const fills: (Fill | undefined)[] = [];
  const borders: (Border | undefined)[] = [];
  const xfToId: number[] = [];
  const xfIsDate: boolean[] = [];
  const dxfs: Style[] = [];
  const styleXfs: Style[] = [];
  const cellXfs: { style: Mutable<Style>; xfId: number; code: string | undefined; numFmtId: number }[] = [];
  const cellStyles: { name: string; xfId: number; builtinId?: number }[] = [];

  /** One <xf> (cellStyleXfs or cellXfs) → style; the tokenizer is on its open tag. */
  const readXf = (): { style: Mutable<Style>; xfId: number; code: string | undefined; numFmtId: number } => {
    const a = tok.attrs;
    const numFmtId = parseIntOr(a['numFmtId'], 0);
    const fontId = parseIntOr(a['fontId'], 0);
    const xfId = parseIntOr(a['xfId'], 0);
    const style: Mutable<Style> = {};
    const font = fonts[fontId];
    if (font && fontId > 0) style.font = font; // font 0 = workbook default (see setDefaultFont)
    const fill = fills[parseIntOr(a['fillId'], 0)];
    if (fill) style.fill = fill;
    const border = borders[parseIntOr(a['borderId'], 0)];
    if (border) style.border = border;
    const code = numFmts.get(numFmtId) ?? BUILTIN_NUMFMTS.get(numFmtId);
    if (code && numFmtId !== 0) style.numFmt = code;
    forEachChild(tok, (child) => {
      if (child === 'alignment') style.alignment = parseAlignment(tok.attrs);
      else if (child === 'protection') style.protection = parseProtection(tok.attrs);
      else if (child === 'extLst') {
        forEachChild(tok, (ext) => {
          if (ext === 'ext' && tok.attrs['uri'] === CHECKBOX_URI) style.checkbox = true;
        });
      }
    });
    return { style, xfId, code, numFmtId };
  };

  for (let t = tok.next(); t !== END; t = tok.next()) {
    if (t !== OPEN) continue;
    switch (tok.name) {
      case 'numFmts':
        forEachChild(tok, (n) => {
          if (n !== 'numFmt') return;
          const id = parseIntOr(tok.attrs['numFmtId'], -1);
          const code = tok.attrs['formatCode'];
          if (id >= 0 && code !== undefined) numFmts.set(id, code);
        });
        break;
      case 'fonts':
        forEachChild(tok, (n) => {
          if (n === 'font') fonts.push(parseFont(tok));
        });
        break;
      case 'fills':
        forEachChild(tok, (n) => {
          if (n === 'fill') fills.push(parseFill(tok));
        });
        break;
      case 'borders':
        forEachChild(tok, (n) => {
          if (n === 'border') borders.push(parseBorder(tok));
        });
        break;
      case 'cellStyleXfs':
        forEachChild(tok, (n) => {
          if (n === 'xf') styleXfs.push(readXf().style);
        });
        break;
      case 'cellXfs':
        forEachChild(tok, (n) => {
          if (n === 'xf') cellXfs.push(readXf());
        });
        break;
      case 'cellStyles':
        forEachChild(tok, (n) => {
          const a = tok.attrs;
          if (n !== 'cellStyle' || a['name'] === undefined) return;
          const builtinId = parseOptionalNumber(a['builtinId']);
          cellStyles.push({ name: a['name'], xfId: parseIntOr(a['xfId'], 0), ...(builtinId !== undefined ? { builtinId } : {}) });
        });
        break;
      case 'dxfs':
        forEachChild(tok, (n) => {
          if (n !== 'dxf') return;
          const d: Mutable<Style> = {};
          forEachChild(tok, (child) => {
            if (child === 'font') d.font = parseFont(tok);
            else if (child === 'fill') {
              const f = parseFill(tok);
              // dxf solid fills carry their colour in bgColor
              if (f && f.type === 'pattern' && f.pattern === 'solid' && f.fgColor === undefined && f.bgColor !== undefined) d.fill = { type: 'solid', color: f.bgColor };
              else if (f) d.fill = f;
            } else if (child === 'border') {
              const b = parseBorder(tok);
              if (b) d.border = b;
            } else if (child === 'numFmt' && tok.attrs['formatCode'] !== undefined) d.numFmt = tok.attrs['formatCode'];
          });
          dxfs.push(d);
        });
        break;
      default:
        if (tok.name !== 'styleSheet') tok.skip(); // cellStyleXfs, tableStyles, colors, extLst…
    }
  }
  if (fonts[0]) pool.setDefaultFont(fonts[0]);
  // Named styles first (they are listed after cellXfs in the file), then the cell formats.
  const nameOfXf = new Map<number, string>();
  for (const cs of cellStyles) {
    if (cs.xfId === 0 || cs.builtinId === 0 || nameOfXf.has(cs.xfId)) continue;
    nameOfXf.set(cs.xfId, cs.name);
    pool.registerNamedStyle(cs.name, styleXfs[cs.xfId] ?? {}, cs.builtinId);
  }
  for (const { style, xfId, code, numFmtId } of cellXfs) {
    const name = nameOfXf.get(xfId);
    if (name) style.name = name;
    xfToId.push(pool.intern(style));
    xfIsDate.push(code !== undefined ? isDateFormat(code) : isBuiltinDateId(numFmtId));
  }
  return { xfToId, xfIsDate, dxfs };
}

const CHECKBOX_URI = '{C7286773-470A-42A8-94C5-96B5CB345126}';
