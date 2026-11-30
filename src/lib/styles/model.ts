/** Public style model. Every field optional; styles are immutable values (interned by the pool). */

/** "#RRGGBB", "#AARRGGBB", a theme color with optional tint, or a legacy indexed color. */
export type Color = string | { readonly theme: number; readonly tint?: number } | { readonly indexed: number };

export type UnderlineStyle = 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';

export interface Font {
  readonly name?: string;
  readonly size?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean | UnderlineStyle;
  readonly strike?: boolean;
  readonly color?: Color;
  readonly vertAlign?: 'superscript' | 'subscript';
  /** Font family class (1 Roman, 2 Swiss, 3 Modern, 4 Script, 5 Decorative). */
  readonly family?: number;
  readonly scheme?: 'major' | 'minor';
  readonly outline?: boolean;
  readonly shadow?: boolean;
}

export type PatternType =
  | 'none' | 'solid' | 'mediumGray' | 'darkGray' | 'lightGray' | 'darkHorizontal' | 'darkVertical'
  | 'darkDown' | 'darkUp' | 'darkGrid' | 'darkTrellis' | 'lightHorizontal' | 'lightVertical'
  | 'lightDown' | 'lightUp' | 'lightGrid' | 'lightTrellis' | 'gray125' | 'gray0625';

export interface SolidFill {
  readonly type: 'solid';
  readonly color: Color;
}

export interface PatternFill {
  readonly type: 'pattern';
  readonly pattern: PatternType;
  readonly fgColor?: Color;
  readonly bgColor?: Color;
}

export interface GradientStop {
  readonly position: number;
  readonly color: Color;
}

export interface GradientFill {
  readonly type: 'gradient';
  readonly gradient?: 'linear' | 'path';
  readonly degree?: number;
  readonly left?: number;
  readonly right?: number;
  readonly top?: number;
  readonly bottom?: number;
  readonly stops: readonly GradientStop[];
}

export type Fill = SolidFill | PatternFill | GradientFill;

export type BorderStyle =
  | 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double' | 'hair' | 'mediumDashed'
  | 'dashDot' | 'mediumDashDot' | 'dashDotDot' | 'mediumDashDotDot' | 'slantDashDot';

export interface BorderSide {
  readonly style: BorderStyle;
  readonly color?: Color;
}

export interface Border {
  readonly left?: BorderSide;
  readonly right?: BorderSide;
  readonly top?: BorderSide;
  readonly bottom?: BorderSide;
  readonly diagonal?: BorderSide;
  readonly diagonalUp?: boolean;
  readonly diagonalDown?: boolean;
}

export interface Alignment {
  readonly horizontal?:
    | 'general' | 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
  readonly vertical?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
  readonly wrapText?: boolean;
  readonly shrinkToFit?: boolean;
  readonly indent?: number;
  /** 0–90 counter-clockwise, 91–180 clockwise (Excel encoding), 255 = vertical text. */
  readonly textRotation?: number;
  readonly readingOrder?: 'context' | 'ltr' | 'rtl';
}

export interface Protection {
  readonly locked?: boolean;
  readonly hidden?: boolean;
}

export interface Style {
  readonly font?: Font;
  readonly fill?: Fill;
  readonly border?: Border;
  readonly alignment?: Alignment;
  readonly protection?: Protection;
  /** Number format code, e.g. "0.00", "yyyy-mm-dd", "#,##0 \"USD\"". */
  readonly numFmt?: string;
  /** Named cell style this formatting is based on (e.g. "Good"); the other fields override it. */
  readonly name?: string;
  /** Show the cell's TRUE/FALSE value as a checkbox (Excel 365 / 2024). */
  readonly checkbox?: boolean;
}
