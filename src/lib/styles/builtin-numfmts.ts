/** Locale-independent built-in number formats (ECMA-376 Part 1, 18.8.30). Custom ids start at 164. */
export const BUILTIN_NUMFMTS: ReadonlyMap<number, string> = /* @__PURE__ */ new Map<number, string>([
  [0, 'General'],
  [1, '0'],
  [2, '0.00'],
  [3, '#,##0'],
  [4, '#,##0.00'],
  [9, '0%'],
  [10, '0.00%'],
  [11, '0.00E+00'],
  [12, '# ?/?'],
  [13, '# ??/??'],
  [14, 'mm-dd-yy'],
  [15, 'd-mmm-yy'],
  [16, 'd-mmm'],
  [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'],
  [19, 'h:mm:ss AM/PM'],
  [20, 'h:mm'],
  [21, 'h:mm:ss'],
  [22, 'm/d/yy h:mm'],
  [37, '#,##0 ;(#,##0)'],
  [38, '#,##0 ;[Red](#,##0)'],
  [39, '#,##0.00;(#,##0.00)'],
  [40, '#,##0.00;[Red](#,##0.00)'],
  [45, 'mm:ss'],
  [46, '[h]:mm:ss'],
  [47, 'mmss.0'],
  [48, '##0.0E+0'],
  [49, '@'],
]);

let reverse: Map<string, number> | undefined;

export function builtinIdFor(format: string): number | undefined {
  if (!reverse) {
    reverse = new Map();
    for (const [id, f] of BUILTIN_NUMFMTS) reverse.set(f, id);
  }
  return reverse.get(format);
}

export const FIRST_CUSTOM_NUMFMT = 164;

/** Built-in ids that are dates/times, including locale-specific ones (27–36, 50–58). */
export function isBuiltinDateId(id: number): boolean {
  return (id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58);
}

/**
 * True when a format code renders a date/time: a d, m, y, h or s token outside quoted text,
 * escaped characters and [color]/[condition] brackets. Elapsed-time brackets ([h], [mm], [ss])
 * count as time. Linear scan.
 */
export function isDateFormat(code: string): boolean {
  if (code === 'General' || code === '@') return false;
  let i = 0;
  while (i < code.length) {
    const c = code[i] as string;
    if (c === '"') {
      const end = code.indexOf('"', i + 1);
      i = end < 0 ? code.length : end + 1;
      continue;
    }
    if (c === '\\' || c === '_' || c === '*') {
      i += 2;
      continue;
    }
    if (c === '[') {
      const end = code.indexOf(']', i + 1);
      const inner = (end < 0 ? code.slice(i + 1) : code.slice(i + 1, end)).toLowerCase();
      if (/^(h+|m+|s+)$/.test(inner)) return true;
      i = end < 0 ? code.length : end + 1;
      continue;
    }
    const l = c.toLowerCase();
    if (l === 'd' || l === 'm' || l === 'y' || l === 'h' || l === 's') return true;
    i++;
  }
  return false;
}
