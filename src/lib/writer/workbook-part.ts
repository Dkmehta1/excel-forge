/** `xl/workbook.xml` and document property parts. */
import { parseRange, qualifiedRange } from '../core/address';
import { legacyPasswordHash } from '../core/password';
import type { Workbook } from '../core/workbook';
import { R_NS } from '../opc/relationships';
import { MAIN_NS } from '../styles/serialize';
import { escapeText } from '../xml/escape';
import { XML_DECLARATION, formatAttrs } from '../xml/writer';

/** Preserved fragment with its r:id values remapped to the newly written relationship ids. */
/** One element for a slot, merging kept fragments (remapped ids) and newly created children. */
function fragment(wb: Workbook, slot: 'externalReferences' | 'pivotCaches', idMap: ReadonlyMap<string, string>, extra: readonly string[] = []): string {
  const open = new RegExp(`^<${slot}[^>]*>|</${slot}>$|^<${slot}[^>]*/>$`, 'g');
  const inner = wb.extraWorkbookXml
    .filter((x) => x.slot === slot)
    .map((f) => f.xml.replace(/\br:id="([^"]*)"/g, (m, id: string) => (idMap.has(id) ? `r:id="${idMap.get(id)}"` : m)).replace(open, ''))
    .join('') + extra.join('');
  return inner ? `<${slot}>${inner}</${slot}>` : '';
}

export function workbookXml(wb: Workbook, sheetRelIds: readonly string[], activeTab: number, idMap: ReadonlyMap<string, string> = new Map(), pivotCaches: readonly string[] = []): string {
  let x = `${XML_DECLARATION}<workbook xmlns="${MAIN_NS}" xmlns:r="${R_NS}">`;
  x += `<workbookPr${wb.date1904 ? ' date1904="1"' : ''}/>`;
  const p = wb.protection;
  if (p) {
    const hash = p.password ? legacyPasswordHash(p.password) : p.passwordHash;
    x += `<workbookProtection${formatAttrs({ workbookPassword: hash, lockStructure: p.lockStructure, lockWindows: p.lockWindows })}/>`;
  }
  x += `<bookViews><workbookView activeTab="${activeTab}"/></bookViews>`;
  x += '<sheets>';
  wb.worksheets.forEach((ws, i) => {
    x += `<sheet${formatAttrs({
      name: ws.name,
      sheetId: i + 1,
      state: ws.state === 'visible' ? undefined : ws.state,
      'r:id': sheetRelIds[i],
    })}/>`;
  });
  x += '</sheets>';

  const names: string[] = [];
  for (const n of wb.definedNames) {
    const local = n.scope ? wb.worksheets.indexOf(n.scope) : -1;
    names.push(
      `<definedName${formatAttrs({
        name: n.name,
        comment: n.comment,
        localSheetId: local >= 0 ? local : undefined,
        hidden: n.hidden,
      })}>${escapeText(n.ref)}</definedName>`,
    );
  }
  // Excel stores each sheet's AutoFilter range in a hidden built-in name.
  wb.worksheets.forEach((ws, i) => {
    const af = ws.autoFilter;
    if (!af || wb.getDefinedName('_xlnm._FilterDatabase', ws, true)) return;
    names.push(
      `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${escapeText(
        qualifiedRange(ws.name, parseRange(af)),
      )}</definedName>`,
    );
  });
  x += fragment(wb, 'externalReferences', idMap); // CT_Workbook: before definedNames
  if (names.length) x += `<definedNames>${names.join('')}</definedNames>`;

  x += `<calcPr calcId="191029"${wb.calc.fullCalcOnLoad ? ' fullCalcOnLoad="1"' : ''}/>`;
  x += fragment(wb, 'pivotCaches', idMap, pivotCaches); // after calcPr
  return `${x}</workbook>`;
}

function w3cdtf(d: Date): string {
  return d.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

export function corePropsXml(wb: Workbook, now: Date): string {
  const p = wb.properties;
  const el = (tag: string, v: string | undefined): string => (v ? `<${tag}>${escapeText(v)}</${tag}>` : '');
  return (
    `${XML_DECLARATION}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    el('dc:title', p.title) +
    el('dc:subject', p.subject) +
    el('dc:creator', p.creator) +
    el('cp:keywords', p.keywords) +
    el('dc:description', p.description) +
    el('cp:lastModifiedBy', p.lastModifiedBy ?? p.creator) +
    el('cp:category', p.category) +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${w3cdtf(p.created ?? now)}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${w3cdtf(p.modified ?? now)}</dcterms:modified>` +
    '</cp:coreProperties>'
  );
}

/** docProps/custom.xml, or undefined when there are no custom properties. */
export function customPropsXml(wb: Workbook): string | undefined {
  const custom = wb.properties.custom;
  const keys = custom ? Object.keys(custom) : [];
  if (!custom || keys.length === 0) return undefined;
  let x = `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`;
  keys.forEach((name, i) => {
    const v = custom[name];
    const typed =
      typeof v === 'boolean' ? `<vt:bool>${v}</vt:bool>`
      : typeof v === 'number' ? (Number.isInteger(v) && Math.abs(v) < 2 ** 31 ? `<vt:i4>${v}</vt:i4>` : `<vt:r8>${v}</vt:r8>`)
      : v instanceof Date ? `<vt:filetime>${w3cdtf(v)}</vt:filetime>`
      : `<vt:lpwstr>${escapeText(String(v))}</vt:lpwstr>`;
    x += `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${i + 2}"${formatAttrs({ name })}>${typed}</property>`;
  });
  return `${x}</Properties>`;
}

export function appPropsXml(wb: Workbook): string {
  const p = wb.properties;
  return (
    `${XML_DECLARATION}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ` +
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    '<Application>excel-forge</Application>' +
    (p.manager ? `<Manager>${escapeText(p.manager)}</Manager>` : '') +
    (p.company ? `<Company>${escapeText(p.company)}</Company>` : '') +
    '</Properties>'
  );
}
