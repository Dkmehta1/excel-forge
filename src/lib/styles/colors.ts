/** Color normalisation and serialization. */
import { InvalidValueError } from '../core/errors';
import type { Color } from './model';

/** "#RGB" / "#RRGGBB" / "#AARRGGBB" / "RRGGBB" → "FFRRGGBB" (ARGB, upper case). */
export function toArgb(color: string): string {
  let hex = color.startsWith('#') ? color.slice(1) : color;
  if (!/^[0-9A-Fa-f]+$/.test(hex)) throw new InvalidValueError(`Invalid color "${color}"`);
  if (hex.length === 3) hex = hex.replace(/./g, (c) => c + c);
  if (hex.length === 6) hex = `FF${hex}`;
  if (hex.length !== 8) throw new InvalidValueError(`Invalid color "${color}"`);
  return hex.toUpperCase();
}

/** Canonical form used for interning and the public getter. */
export function normalizeColor(color: Color): Color {
  if (typeof color === 'string') return `#${toArgb(color)}`;
  if ('theme' in color) {
    return color.tint !== undefined && color.tint !== 0 ? { theme: color.theme, tint: color.tint } : { theme: color.theme };
  }
  return { indexed: color.indexed };
}

/** Attribute string for a CT_Color element, e.g. ` rgb="FF4472C4"`. */
export function colorAttrs(color: Color): string {
  if (typeof color === 'string') return ` rgb="${toArgb(color)}"`;
  if ('theme' in color) return ` theme="${color.theme}"${color.tint ? ` tint="${color.tint}"` : ''}`;
  return ` indexed="${color.indexed}"`;
}

export function colorElement(name: string, color: Color | undefined): string {
  return color === undefined ? '' : `<${name}${colorAttrs(color)}/>`;
}
