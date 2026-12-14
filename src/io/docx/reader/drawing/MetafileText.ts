import { escapeXml } from "../../ooxml/XmlEscape";
import { EmfRecord, rectangle, type Point, type Rect } from "./EmfPlusRecords";

export interface MetafileFont {
  family: string;
  size: number;
  style: number;
}

export interface GdiFont extends MetafileFont {
  charset: number;
  angle: number;
}

export const DEFAULT_FONT: GdiFont = { family: "Arial", size: 12, style: 0, charset: 1, angle: 0 };

export function fontAttributes(font: MetafileFont, ink: string): string {
  const family = escapeXml(font.family.replace(/["\\\u0000-\u001f\ufffe\uffff]/g, ""));
  const decoration = [font.style & 4 ? "underline" : "", font.style & 8 ? "line-through" : ""].join(" ").trim();
  return `fill="${ink}" font-size="${font.size}" font-family="&quot;${family}&quot;, Microsoft YaHei, PingFang SC, Noto Sans CJK SC, sans-serif"`
    + (font.style & 1 ? ' font-weight="bold"' : "") + (font.style & 2 ? ' font-style="italic"' : "")
    + (decoration ? ` text-decoration="${decoration}"` : "");
}

export function svgText(text: string): string {
  return escapeXml(text.replace(/[\u0000-\u001f\ufffe\uffff]/g, ""));
}

// GDI stores the code page in LOGFONT, not in each TextOut record.
function ansi(bytes: Uint8Array, charset: number): string {
  const encodings: Record<number, string> = {
    128: "shift_jis", 129: "euc-kr", 134: "gbk", 136: "big5", 161: "windows-1253",
    162: "windows-1254", 177: "windows-1255", 178: "windows-1256", 204: "windows-1251",
    222: "windows-874", 238: "windows-1250",
  };
  return new TextDecoder(encodings[charset] ?? "windows-1252").decode(bytes);
}

export function readGdiFont(data: EmfRecord, emf: boolean): GdiFont {
  // EMR_EXTCREATEFONTINDIRECTW starts with a handle followed by LOGFONTW.
  const at = emf ? 24 : 10;
  const charset = data.u8(at + 3);
  const size = Math.abs(emf ? data.i32(4) : data.i16(0)) || DEFAULT_FONT.size;
  const weight = emf ? data.i32(20) : data.i16(8);
  const style = (weight >= 600 ? 1 : 0) | (data.u8(at) ? 2 : 0)
    | (data.u8(at + 1) ? 4 : 0) | (data.u8(at + 2) ? 8 : 0);
  const family = emf ? data.text(32, 32) : ansi(data.slice(18, Math.min(32, data.size - 18)), charset);
  return { family: family.split("\0")[0] || DEFAULT_FONT.family, size, style, charset,
    angle: -(emf ? data.i32(12) : data.i16(4)) / 10 };
}

interface TextState {
  font: GdiFont;
  ink: string;
  background: string;
  align: number;
  cursor: Point;
}

export function gdiText(data: EmfRecord, emf: boolean, type: number, state: TextState,
  clip: (rect: Rect) => string): string | undefined {
  const basic = !emf && type === 0x0521;
  const count = emf ? data.u32(36) : data.u16(basic ? 0 : 4);
  const options = basic ? 0 : emf ? data.u32(44) : data.u16(6);
  // ETO_GLYPH_INDEX contains font-specific glyph numbers rather than characters.
  if (count > 32768 || (options & 0x10)) return;
  const hasBox = !!(options & 6);
  const wide = emf && type === 84;
  const start = emf ? data.u32(40) - 8 : basic ? 2 : hasBox ? 16 : 8;
  if (emf && count && start < 48) return;
  const { font, align } = state;
  const value = !count ? "" : wide ? data.text(start, count) : ansi(data.slice(start, count), font.charset);
  const ref = basic ? 2 + count + (count & 1) : 0;
  const [x, y] = align & 1 ? state.cursor : emf ? [data.i32(28), data.i32(32)] : [data.i16(ref + 2), data.i16(ref)];
  const anchor = (align & 6) === 6 ? "middle" : align & 2 ? "end" : "start";
  const baseline = (align & 24) === 24 ? "alphabetic" : align & 8 ? "text-after-edge" : "text-before-edge";
  const rotate = font.angle ? ` transform="rotate(${font.angle} ${x} ${y})"` : "";
  let width = 0;
  const dx = emf && data.has(64, 4) ? data.u32(64) : 0;
  if (dx && count) {
    const stride = options & 0x2000 ? 8 : 4;
    if (dx < 76 || !data.has(dx - 8, count * stride)) return;
    for (let i = 0; i < count; i++) width += data.i32(dx - 8 + i * stride);
  }
  if (align & 1) state.cursor = [x + (width || Array.from(value).length * font.size), y];
  const length = width > 0 && value.length > 1 ? ` textLength="${width}" lengthAdjust="spacingAndGlyphs"` : "";
  let xml = value ? `<text x="${x}" y="${y}" ${fontAttributes(font, state.ink)} text-anchor="${anchor}" dominant-baseline="${baseline}" xml:space="preserve"${rotate}${length}>${svgText(value)}</text>` : "";
  if (hasBox) {
    const coord = (index: number) => emf ? data.i32(48 + 4 * index) : data.i16(8 + 2 * index);
    const rect: Rect = [coord(0), coord(1), coord(2) - coord(0), coord(3) - coord(1)];
    if (rect[2] <= 0 || rect[3] <= 0) return options & 4 ? "" : xml;
    if (options & 4) xml = `<g clip-path="url(#${clip(rect)})">${xml}</g>`;
    if (options & 2) xml = `<rect ${rectangle(rect)} fill="${state.background}"/>` + xml;
  }
  return xml;
}
