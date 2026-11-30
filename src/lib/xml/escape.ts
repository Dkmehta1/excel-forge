/**
 * XML escaping plus the OOXML `ST_Xstring` `_xHHHH_` convention for characters that XML 1.0
 * cannot carry (control characters, lone surrogates, U+FFFE/U+FFFF).
 */

// Single character classes only: linear time, no backtracking.
const NEEDS_TEXT_ESCAPE = /[&<>]/;
const NEEDS_ATTR_ESCAPE = /[&<>"\t\n\r]/;
// Characters that are not allowed in XML 1.0 documents.
// eslint-disable-next-line no-control-regex
const XML_INVALID = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
// eslint-disable-next-line no-control-regex
const XML_INVALID_G = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;
const XSTRING_ESCAPE = /_x[0-9A-Fa-f]{4}_/;
const XSTRING_ESCAPE_G = /_x[0-9A-Fa-f]{4}_/g;

function hex4(code: number): string {
  return code.toString(16).toUpperCase().padStart(4, '0');
}

export function escapeText(s: string): string {
  if (!NEEDS_TEXT_ESCAPE.test(s)) return s;
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

export function escapeAttr(s: string): string {
  if (!NEEDS_ATTR_ESCAPE.test(s)) return s;
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\t/g, '&#9;')
    .replace(/\n/g, '&#10;')
    .replace(/\r/g, '&#13;');
}

/**
 * Encode a string for an OOXML `ST_Xstring` (cell text, shared strings): literal `_xHHHH_`
 * sequences get their underscore escaped (`_x005F_`), XML-invalid characters become `_xHHHH_`.
 * Result still needs `escapeText` / `escapeAttr`.
 */
export function encodeXstring(s: string): string {
  let out = s;
  if (XSTRING_ESCAPE.test(out)) out = out.replace(XSTRING_ESCAPE_G, (m) => `_x005F${m}`);
  if (XML_INVALID.test(out)) out = out.replace(XML_INVALID_G, (c) => `_x${hex4(c.charCodeAt(0))}_`);
  return out;
}

/** Decode `_xHHHH_` escapes (inverse of `encodeXstring`). */
export function decodeXstring(s: string): string {
  if (s.indexOf('_x') < 0) return s;
  return s.replace(XSTRING_ESCAPE_G, (m) => String.fromCharCode(parseInt(m.slice(2, 6), 16)));
}

/** Text with leading/trailing whitespace or line breaks needs `xml:space="preserve"`. */
export function needsPreserve(s: string): boolean {
  if (s.length === 0) return false;
  const first = s.charCodeAt(0);
  const last = s.charCodeAt(s.length - 1);
  return (
    first === 32 || first === 9 || first === 10 || first === 13 ||
    last === 32 || last === 9 || last === 10 || last === 13 ||
    s.includes('\n') || s.includes('\t')
  );
}

/** Element `<t>` for cell/shared-string text, with preserve flag and escaping. */
export function textElement(name: string, s: string): string {
  const body = escapeText(encodeXstring(s));
  return needsPreserve(s) ? `<${name} xml:space="preserve">${body}</${name}>` : `<${name}>${body}</${name}>`;
}
