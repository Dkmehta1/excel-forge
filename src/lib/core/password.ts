/**
 * Excel's legacy 16-bit password verifier (ECMA-376 Part 4, 14.7.1), used by sheet and workbook
 * protection. It only deters casual editing — it is not encryption and is trivially reversible,
 * exactly like protection set from Excel's own UI.
 */
export function legacyPasswordHash(password: string): string {
  let hash = 0;
  for (let i = 0; i < password.length; i++) {
    let value = password.charCodeAt(i) << (i + 1);
    const rotated = value >> 15;
    value &= 0x7fff;
    hash ^= value | rotated;
  }
  hash ^= password.length;
  hash ^= 0xce4b;
  return hash.toString(16).toUpperCase().padStart(4, '0');
}
