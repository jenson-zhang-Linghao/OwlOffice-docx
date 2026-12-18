import type { Document } from "../../../model/document/Document";
import type { Section } from "../../../model/document/Section";
import { flagOn, type ParagraphAttrs } from "../../../model/style/ParagraphAttrs";
import type { RunStyle } from "../../../model/style/RunStyle";
import { pxToTwip } from "../../../shared/units";
import { BREAKS, PAGE_FORMATS } from "../DocSections";
import { writeTabs } from "../DocTabs";
import { indexedColor } from "../DocStyles";
import { FORMATS } from "../DocNumbering";
import { Bytes } from "./Bytes";

export function choice(values: readonly string[], value?: string, fallback = 0): number {
  const index = value ? values.indexOf(value) : -1;
  return index < 0 ? fallback : index;
}

export function palette(color?: string): number {
  if (color) {
    for (let i = 1; i <= 16; i++) if (indexedColor(i) === color.toUpperCase()) return i;
  }
  return 0;
}

function indents(p: Omit<ParagraphAttrs, "ilvl">, out: Bytes) {
  // Word needs logical indents on list levels as well as the legacy values.
  const first = p.firstLineTwip || -(p.hangingTwip || 0);
  if (p.leftTwip != null) out.u16(0x840f).u16(p.leftTwip).u16(0x845e).u16(p.leftTwip);
  if (p.rightTwip != null) out.u16(0x840e).u16(p.rightTwip).u16(0x845d).u16(p.rightTwip);
  if (p.firstLineTwip != null || p.hangingTwip != null) out.u16(0x8411).u16(first).u16(0x8460).u16(first);
  if (p.leftChars != null) out.u16(0x4456).u16(p.leftChars);
  if (p.rightChars != null) out.u16(0x4455).u16(p.rightChars);
  if (p.firstLineChars != null || p.hangingChars != null) out.u16(0x4457).u16(p.firstLineChars || -(p.hangingChars || 0));
}

const flags = [
  ["contextualSpacing", 0x246d], ["keepLines", 0x2405], ["keepNext", 0x2406], ["pageBreakBefore", 0x2407], ["widowControl", 0x2431],
  ["kinsoku", 0x2433], ["wordWrap", 0x2434], ["overflowPunct", 0x2435], ["autoSpaceDE", 0x2437],
  ["autoSpaceDN", 0x2438], ["snapToGrid", 0x2447], ["beforeAutospacing", 0x245b], ["afterAutospacing", 0x245c],
] as const;

export class Properties {
  private fonts = ["Times New Roman", "Symbol", "Arial", "宋体"];
  private lists = new Map<string, number>();

  constructor(private readonly doc: Document) {}

  paragraph(p: ParagraphAttrs, index: number): Bytes {
    const out = new Bytes().u16(index);
    writeTabs(out, p.tabs);
    if (p.textAlignment) out.u16(0x4439).u16(choice(["top", "center", "baseline", "bottom", "auto"], p.textAlignment, 4));
    if (p.ilvl != null) out.u16(0x260a).u8(Number(p.ilvl));
    if (p.numId === "0") out.u16(0x460b).u16(0);
    if (p.textAlign) out.u16(0x2403).u8(choice(["left", "center", "right", "both", "distribute"], p.textAlign));
    if (p.outlineLevel) out.u16(0x2640).u8(p.outlineLevel - 1);
    for (const [key, code] of flags) if (p[key] != null) out.u16(code).u8(Number(flagOn(p[key])));
    if (p.numId && p.numId !== "0" && this.doc.numbering.getLevel(p.numId, p.ilvl ?? "0")) {
      if (!this.lists.has(p.numId)) this.lists.set(p.numId, this.lists.size + 1);
      out.u16(0x460b).u16(this.lists.get(p.numId)!);
    }
    indents(p, out);
    if (p.line) out.u16(0x6412).u16(Number(p.line) * (p.lineRule === "exact" ? -1 : 1))
      .u16(Number(!p.lineRule || p.lineRule === "auto"));
    if (p.before) out.u16(0xa413).u16(Number(p.before));
    if (p.after) out.u16(0xa414).u16(Number(p.after));
    if (p.beforeLines) out.u16(0x4458).u16(Number(p.beforeLines));
    if (p.afterLines) out.u16(0x4459).u16(Number(p.afterLines));
    return out;
  }

  fontIndex(name: string | undefined, fallback: number): number {
    if (!name) return fallback;
    name = name.split(",")[0].replace(/['"]/g, "").trim().slice(0, 31);
    const index = this.fonts.indexOf(name);
    return index < 0 ? this.fonts.push(name) - 1 : index;
  }

  run(s: RunStyle, styleBase?: RunStyle): Bytes {
    const out = new Bytes();
    const font = (code: number, name?: string) => {
      if (name) out.u16(code).u16(this.fontIndex(name, 0));
    };
    font(0x4a4f, s.fontFamily || s.wAscii);
    font(0x4a50, s.fontFamily || s.wEastAsia);
    font(0x4a51, s.fontFamily || s.wHAnsi || s.wAscii);
    font(0x4a5e, s.fontFamily || s.wCs);
    if (s.wHint) out.u16(0x286f).u8(choice(["default", "eastAsia", "cs"], s.wHint));
    const size = s.fontSizeHalfPoint ?? (s.fontSizePx && Math.round(s.fontSizePx * 1.5));
    if (size) out.u16(0x4a43).u16(size);
    for (const [key, code] of [["bold", 0x0835], ["italic", 0x0836], ["strike", 0x0837], ["smallCaps", 0x083a]] as const) {
      if (!Object.hasOwn(s, key)) continue;
      if (!styleBase) out.u16(code).u8(Number(!!s[key]));
      else if (!!s[key] !== !!styleBase[key]) out.u16(code).u8(0x81);
    }
    if (s.underline) out.u16(0x2a3e).u8(choice(["none", "single", "words", "double", "dotted", "", "thick", "dash", "dotDash", "dotDotDash", "", "wave"], s.underline, 1));
    if (s.vertAlign) out.u16(0x2a48).u8(choice(["baseline", "superscript", "subscript"], s.vertAlign));
    if (s.characterSpacingTwip != null) out.u16(0x8840).u16(s.characterSpacingTwip);
    if (s.kerningHalfPoint != null) out.u16(0x484b).u16(s.kerningHalfPoint);
    if (s.characterScale) out.u16(0x4852).u16(s.characterScale);
    if (Object.hasOwn(s, "highlight")) out.u16(0x2a0c).u8(palette(s.highlight));
    if (!s.color && Object.hasOwn(s, "color")) out.u16(0x2a42).u8(0);
    const rgb = s.color?.replace(/^#/, "");
    if (rgb && /^[a-f\d]{6}$/i.test(rgb)) {
      const color = parseInt(rgb, 16);
      out.u16(0x6870).u8(color >> 16).u8(color >> 8).u8(color).u8(0);
    }
    return out;
  }

  fontTable(): Uint8Array {
    const table = new Bytes().u16(this.fonts.length).u16(0);
    for (const name of this.fonts) {
      const charset = name === "Symbol" ? 2 : /[\u3400-\u9fff]/.test(name) ? 134 : 0;
      table.u8(41 + 2 * name.length).u8(0x06).u16(400).u8(charset).zeros(35).text(name).u16(0);
    }
    return table.bytes();
  }

  numbering() {
    if (!this.lists.size) return;
    const definitions = new Bytes().u16(this.lists.size);
    const levels = new Bytes();
    const overrides = new Bytes().u32(this.lists.size);
    for (const [id, index] of this.lists) {
      definitions.u32(index).u32(0);
      for (let i = 0; i < 9; i++) definitions.u16(0xfff);
      definitions.u16(0);
      overrides.u32(index).zeros(12);
      for (let i = 0; i < 9; i++) {
        const level = this.doc.numbering.getLevel(id, String(i)) ?? { start: 1, numFmt: "decimal", lvlText: "%" + (i + 1) + "." };
        const format = Object.keys(FORMATS).find(k => FORMATS[Number(k)] === level.numFmt);
        const pap = new Bytes();
        indents(level, pap);
        const chp = this.run({ wAscii: level.font });
        const positions = new Uint8Array(9);
        let next = 0;
        const text = level.lvlText.replace(/%([1-9])/g, (_, digit, pos) => {
          positions[next] = pos - next + 1;
          next++;
          return String.fromCharCode(Number(digit) - 1);
        });
        levels.u32(level.start).u8(Number(format ?? 0)).u8(choice(["left", "center", "right"], level.lvlJc) | (level.legal ? 4 : 0))
          .add(positions).u8(choice(["tab", "space", "nothing"], level.suff)).zeros(8)
          .u8(chp.length).u8(pap.length).u16(0).add(pap.bytes()).add(chp.bytes()).u16(text.length).text(text);
      }
    }
    for (let i = 0; i < this.lists.size; i++) overrides.u32(0xffffffff);
    return { definitions, levels, overrides };
  }
}

export function sectionProperties(s: Section): Uint8Array {
  const out = new Bytes().u16(0x3009).u8(choice(BREAKS, s.breakType, 2)).u16(0x300a).u8(Number(s.titlePg));
  const length = (code: number, px?: number) => {
    if (px != null) out.u16(code).u16(pxToTwip(px));
  };
  if (s.orientation === "landscape" || (s.pageWidthPx ?? 0) > (s.pageHeightPx ?? Infinity)) out.u16(0x301d).u8(1);
  length(0xb01f, s.pageWidthPx);
  length(0xb020, s.pageHeightPx);
  length(0xb021, s.leftMarginPx);
  length(0xb022, s.rightMarginPx);
  length(0x9023, s.topMarginPx);
  length(0x9024, s.bottomMarginPx);
  length(0xb025, s.gutterPx);
  if (s.rtlGutter) out.u16(0x322a).u8(1);
  if (s.gridCharSpace != null) out.u16(0x7030).u32(s.gridCharSpace);
  const columns = s.columns;
  const count = columns?.count ?? columns?.items.length ?? 0;
  if (columns && count > 1) {
    const custom = columns.equalWidth === false;
    if (!Number.isInteger(count) || count > 44) throw new Error("DOC 每节最多支持 44 栏，请另存为 DOCX。");
    out.u16(0x500b).u16(count - 1).u16(0x3005).u8(Number(!custom)).u16(0x3019).u8(Number(!!columns.separator));
    length(0x900c, columns.spacingPx);
    if (custom) {
      for (let i = 0; i < count; i++) {
        const item = columns.items[i];
        if (!item?.widthPx) throw new Error("DOC 缺少分栏宽度，请另存为 DOCX。");
        out.u16(0xf203).u8(i).u16(pxToTwip(item.widthPx));
        if (i < count - 1) out.u16(0xf204).u8(i).u16(pxToTwip(item.spacingPx ?? columns.spacingPx ?? 0));
      }
    }
  }
  length(0xb017, s.headerFromEdgePx);
  length(0xb018, s.footerFromEdgePx);
  length(0x9031, s.linePitchPx);
  if (s.pageNumStart != null) out.u16(0x3011).u8(1).u16(0x501c).u16(s.pageNumStart);
  if (s.pageNumFmt) out.u16(0x300e).u8(choice(PAGE_FORMATS, s.pageNumFmt));
  if (s.docGridType) out.u16(0x5032).u16(choice(["default", "linesAndChars", "lines", "snapToChars"], s.docGridType));
  return out.bytes();
}
