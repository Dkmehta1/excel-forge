/** `xl/styles.xml` serializer. Child order follows CT_Stylesheet. */
import { escapeAttr } from '../xml/escape';
import { XML_DECLARATION } from '../xml/writer';
import { colorAttrs, colorElement } from './colors';
import type { StylePool, XfRecord } from './intern';
import type { Alignment, Border, BorderSide, Fill, Font, Protection, Style } from './model';

export const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

export function fontXml(f: Font, tag = 'font', nameTag = 'name'): string {
  let x = `<${tag}>`;
  if (f.bold) x += '<b/>';
  if (f.italic) x += '<i/>';
  if (f.strike) x += '<strike/>';
  if (f.outline) x += '<outline/>';
  if (f.shadow) x += '<shadow/>';
  if (f.underline) x += f.underline === 'single' || f.underline === true ? '<u/>' : `<u val="${f.underline}"/>`;
  if (f.vertAlign) x += `<vertAlign val="${f.vertAlign === 'superscript' ? 'superscript' : 'subscript'}"/>`;
  if (f.size !== undefined) x += `<sz val="${f.size}"/>`;
  x += colorElement('color', f.color);
  if (f.name !== undefined) x += `<${nameTag} val="${escapeAttr(f.name)}"/>`;
  if (f.family !== undefined) x += `<family val="${f.family}"/>`;
  if (f.scheme) x += `<scheme val="${f.scheme}"/>`;
  return `${x}</${tag}>`;
}

function fillXml(f: Fill): string {
  if (f.type === 'solid') {
    return `<fill><patternFill patternType="solid"><fgColor${colorAttrs(f.color)}/><bgColor indexed="64"/></patternFill></fill>`;
  }
  if (f.type === 'pattern') {
    const inner = colorElement('fgColor', f.fgColor) + colorElement('bgColor', f.bgColor);
    return inner
      ? `<fill><patternFill patternType="${f.pattern}">${inner}</patternFill></fill>`
      : `<fill><patternFill patternType="${f.pattern}"/></fill>`;
  }
  let attrs = '';
  if (f.gradient === 'path') {
    attrs = ' type="path"';
    for (const k of ['left', 'right', 'top', 'bottom'] as const) if (f[k] !== undefined) attrs += ` ${k}="${f[k]}"`;
  } else if (f.degree) attrs = ` degree="${f.degree}"`;
  const stops = f.stops.map((s) => `<stop position="${s.position}"><color${colorAttrs(s.color)}/></stop>`).join('');
  return `<fill><gradientFill${attrs}>${stops}</gradientFill></fill>`;
}

function sideXml(name: string, s: BorderSide | undefined): string {
  if (!s) return `<${name}/>`;
  const color = colorElement('color', s.color);
  return color ? `<${name} style="${s.style}">${color}</${name}>` : `<${name} style="${s.style}"/>`;
}

function borderXml(b: Border): string {
  let attrs = '';
  if (b.diagonalUp) attrs += ' diagonalUp="1"';
  if (b.diagonalDown) attrs += ' diagonalDown="1"';
  return (
    `<border${attrs}>` +
    sideXml('left', b.left) + sideXml('right', b.right) + sideXml('top', b.top) +
    sideXml('bottom', b.bottom) + sideXml('diagonal', b.diagonal) +
    '</border>'
  );
}

function alignmentXml(a: Alignment): string {
  let x = '<alignment';
  if (a.horizontal) x += ` horizontal="${a.horizontal}"`;
  if (a.vertical) x += ` vertical="${a.vertical}"`;
  if (a.textRotation) x += ` textRotation="${a.textRotation}"`;
  if (a.wrapText) x += ' wrapText="1"';
  if (a.indent) x += ` indent="${a.indent}"`;
  if (a.shrinkToFit) x += ' shrinkToFit="1"';
  if (a.readingOrder) x += ` readingOrder="${a.readingOrder === 'ltr' ? 1 : a.readingOrder === 'rtl' ? 2 : 0}"`;
  return `${x}/>`;
}

function protectionXml(p: Protection): string {
  let x = '<protection';
  if (p.locked === false) x += ' locked="0"';
  if (p.hidden) x += ' hidden="1"';
  return `${x}/>`;
}

const CHECKBOX_EXT = '<extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><xfpb:xfComplement i="0"/></ext></extLst>';

function xfXml(xf: XfRecord, inCellXfs = true): string {
  let x = `<xf numFmtId="${xf.numFmtId}" fontId="${xf.fontId}" fillId="${xf.fillId}" borderId="${xf.borderId}"${inCellXfs ? ` xfId="${xf.xfId ?? 0}"` : ''}`;
  if (xf.numFmtId) x += ' applyNumberFormat="1"';
  if (xf.fontId) x += ' applyFont="1"';
  if (xf.fillId) x += ' applyFill="1"';
  if (xf.borderId) x += ' applyBorder="1"';
  if (xf.alignment) x += ' applyAlignment="1"';
  if (xf.protection) x += ' applyProtection="1"';
  if (!xf.alignment && !xf.protection && !xf.checkbox) return `${x}/>`;
  return `${x}>${xf.alignment ? alignmentXml(xf.alignment) : ''}${xf.protection ? protectionXml(xf.protection) : ''}${xf.checkbox ? CHECKBOX_EXT : ''}</xf>`;
}

/** Differential format: child order font, numFmt, fill, alignment, border. Solid dxf fills use bgColor. */
function dxfXml(d: Style, pool: StylePool): string {
  let x = '<dxf>';
  if (d.font) {
    const f = d.font;
    x += '<font>';
    if (f.bold) x += '<b/>';
    if (f.italic) x += '<i/>';
    if (f.strike) x += '<strike/>';
    if (f.underline) x += f.underline === 'single' || f.underline === true ? '<u/>' : `<u val="${f.underline}"/>`;
    if (f.size !== undefined) x += `<sz val="${f.size}"/>`;
    x += colorElement('color', f.color);
    if (f.name !== undefined) x += `<name val="${escapeAttr(f.name)}"/>`;
    x += '</font>';
  }
  if (d.numFmt) x += `<numFmt numFmtId="${pool.formatId(d.numFmt)}" formatCode="${escapeAttr(d.numFmt)}"/>`;
  if (d.fill) {
    const fl = d.fill;
    x += fl.type === 'solid'
      ? `<fill><patternFill patternType="solid"><bgColor${colorAttrs(fl.color)}/></patternFill></fill>`
      : fillXml(fl);
  }
  if (d.border) x += borderXml(d.border);
  return `${x}</dxf>`;
}

export function stylesXml(pool: StylePool): string {
  for (const d of pool.dxfs) if (d.numFmt) pool.formatId(d.numFmt); // register before <numFmts> is written
  let x = `${XML_DECLARATION}<styleSheet xmlns="${MAIN_NS}">`;
  if (pool.numFmts.size) {
    x += `<numFmts count="${pool.numFmts.size}">`;
    for (const [code, id] of pool.numFmts) x += `<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`;
    x += '</numFmts>';
  }
  x += `<fonts count="${pool.fonts.length}">${pool.fonts.map((f) => fontXml(f)).join('')}</fonts>`;
  x += `<fills count="${pool.fills.length}">${pool.fills.map(fillXml).join('')}</fills>`;
  x += `<borders count="${pool.borders.length}">${pool.borders.map(borderXml).join('')}</borders>`;
  const named = pool.namedStyles;
  x += `<cellStyleXfs count="${1 + named.length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>${named.map((n) => xfXml(n.xf, false)).join('')}</cellStyleXfs>`;
  x += `<cellXfs count="${pool.xfs.length}">${pool.xfs.map((xf) => xfXml(xf)).join('')}</cellXfs>`;
  x += `<cellStyles count="${1 + named.length}"><cellStyle name="Normal" xfId="0" builtinId="0"/>${named.map((n, i) => `<cellStyle name="${escapeAttr(n.name)}" xfId="${i + 1}"${n.builtinId !== undefined ? ` builtinId="${n.builtinId}"` : ''}/>`).join('')}</cellStyles>`;
  const dxfs = pool.dxfs;
  x += dxfs.length ? `<dxfs count="${dxfs.length}">${dxfs.map((d) => dxfXml(d, pool)).join('')}</dxfs>` : '<dxfs count="0"/>';
  x += '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>';
  return `${x}</styleSheet>`;
}
