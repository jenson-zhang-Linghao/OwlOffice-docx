export interface RunStyle {
  characterStyleId?: string;
  fontFamily?: string;
  fontSizePx?: number;
  fontSizeHalfPoint?: number;
  characterScale?: number;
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
  if (charCode <= 127) {
    return style.wAscii ?? defaultFontFamily("ascii");
  }
  // 汉字、假名、韩文和东亚全角字符始终使用东亚字体。
  const eastAsian = (charCode >= 0x2e80 && charCode <= 0xa4cf) ||
    (charCode >= 0xac00 && charCode <= 0xd7af) ||
    (charCode >= 0xf900 && charCode <= 0xfaff) ||
    (charCode >= 0xfe30 && charCode <= 0xfe4f) ||
    (charCode >= 0xff01 && charCode <= 0xffef) ||
    (charCode >= 0x20000 && charCode <= 0x323af);
  if (eastAsian || (style.wHint === "eastAsia" && charCode >= 0x2000 && charCode <= 0x206f)) {
    return style.wEastAsia ?? defaultFontFamily("eastAsia");
  }
  if (style.wHint === "cs" || (charCode >= 0x0590 && charCode <= 0x08ff)) {
    return style.wCs ?? style.wHAnsi ?? defaultFontFamily("cs");
  }
  return style.wHAnsi ?? style.wAscii ?? defaultFontFamily("hAnsi");
}

export function mergeRunStyle(base: RunStyle | undefined, override: RunStyle | undefined): RunStyle {
  return { ...base, ...override };
}
