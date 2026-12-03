export interface RunStyle {
  characterStyleId?: string;
  fontFamily?: string;
  fontSizePx?: number;
  fontSizeHalfPoint?: number;
  fontSizeCsHalfPoint?: number;
  characterScale?: number;
  characterSpacingTwip?: number;
  kerningHalfPoint?: number;
  color?: string;
  backgroundColor?: string;
  highlight?: string;
  bold?: boolean;
  italic?: boolean;
  smallCaps?: boolean;
  underline?: string;
  strike?: "single" | "double";
  /** baseline 表示取消上下标。 */
  vertAlign?: "superscript" | "subscript" | "baseline";
  wHint?: string;
  complexScript?: boolean;
  rtl?: boolean;
  eastAsiaLanguage?: string;
  wAscii?: string;
  wEastAsia?: string;
  wCs?: string;
  wHAnsi?: string;
}

export function defaultFontFamily(kind: "ascii" | "hAnsi" | "eastAsia" | "cs"): string {
  if (kind === "eastAsia") {
    return "宋体";
  }
  return "Times New Roman";
}

export function resolveFontFamily(style: RunStyle, charCode: number): string {
  if (style.fontFamily) {
    return style.fontFamily;
  }
  if (style.complexScript || style.rtl || style.wHint === "cs") {
    return style.wCs ?? defaultFontFamily("cs");
  }
  const ascii = style.wAscii ?? defaultFontFamily("ascii");
  const hAnsi = style.wHAnsi ?? style.wAscii ?? defaultFontFamily("hAnsi");
  if (charCode <= 0x7f || isComplexScriptCode(charCode)) return ascii;
  const hinted = style.wHint === "eastAsia";
  const eastAsian = between(charCode, 0x1100, 0x11ff) || between(charCode, 0x2f00, 0xa4cf) ||
    between(charCode, 0xac00, 0xd7af) || between(charCode, 0xf900, 0xfaff) ||
    between(charCode, 0xfe30, 0xfe6f) || between(charCode, 0xff00, 0xffef) ||
    between(charCode, 0x20000, 0x323af);
  const chinese = /^zh(?:-|$)/i.test(style.eastAsiaLanguage ?? "");
  const hintedEastAsian = hinted && (
    between(charCode, 0x02b0, 0x03cf) || between(charCode, 0x0400, 0x04ff) ||
    between(charCode, 0x2000, 0x27bf) || between(charCode, 0x2e80, 0x2eff) ||
    between(charCode, 0xe000, 0xf8ff) || between(charCode, 0xfb00, 0xfb1c) ||
    (between(charCode, 0x0100, 0x02af) && (chinese || /gb2312|big5/i.test(style.wEastAsia ?? ""))) ||
    (chinese && between(charCode, 0x1e00, 0x1eff))
  );
  if (eastAsian || hintedEastAsian) {
    return style.wEastAsia?.toLowerCase() === "times new roman" && ascii === hAnsi
      ? ascii : style.wEastAsia ?? defaultFontFamily("eastAsia");
  }
  return hAnsi;
}

export function isComplexScriptCode(code: number): boolean {
  return between(code, 0x0590, 0x07bf) || between(code, 0x08a0, 0x08ff) ||
    between(code, 0xfb1d, 0xfdff) || between(code, 0xfe70, 0xfefe);
}

function between(code: number, first: number, last: number): boolean {
  return code >= first && code <= last;
}

export function mergeRunStyle(base: RunStyle | undefined, override: RunStyle | undefined): RunStyle {
  return { ...base, ...override };
}
