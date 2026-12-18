import type { Document } from "../../model/document/Document";
import type { HeaderFooterType } from "../../model/document/DocumentKind";
import type { SectionBreak } from "../../model/document/PageLabel";
import { Section } from "../../model/document/Section";
import { twipToPx } from "../../shared/units";
import { BinaryWord, DOC_TABLE, Plc, readSprms, sliceBytes } from "./BinaryWord";
import { binaryView } from "./CompoundFile";
import { byteProperty, property } from "./DocStyles";

export const BREAKS: SectionBreak[] = ["continuous", "nextColumn", "nextPage", "evenPage", "oddPage"];
export const PAGE_FORMATS = ["decimal", "upperRoman", "lowerRoman", "upperLetter", "lowerLetter"];
export const HEADER_FOOTER_SLOTS: readonly ["header" | "footer", HeaderFooterType][] = [
  ["header", "even"], ["header", "default"], ["footer", "even"],
  ["footer", "default"], ["header", "first"], ["footer", "first"],
];

export function readSections(binary: BinaryWord): { start: number; section: Section }[] {
  const bytes = binary.table(DOC_TABLE.sections);
  if (!bytes.length) return [{ start: 0, section: new Section() }];
  const plc = new Plc(bytes, 12);
  const result = [];
  for (let i = 0; i < plc.count; i++) {
    const start = plc.position(i);
    if ((i === 0 && start !== 0) || (i > 0 && (start <= plc.position(i - 1) || start > binary.bodyLength))) {
      throw new Error(".doc 节起始位置无效");
    }
    const section = new Section();
    const fc = plc.record(i).getInt32(2, true);
    if (fc !== -1) {
      const size = binaryView(sliceBytes(binary.word, fc, 2)).getUint16(0, true);
      const properties = readSprms(sliceBytes(binary.word, fc + 2, size));
      const unsigned = (code: number) => property(properties, code)?.getUint16(0, true);
      const length = (code: number): number | undefined => {
        const value = unsigned(code);
        return value === undefined ? undefined : twipToPx(value);
      };
      const margin = (code: number): number | undefined => {
        const value = property(properties, code)?.getInt16(0, true);
        return value === undefined ? undefined : twipToPx(value);
      };
      if (byteProperty(properties, 0x301d) === 1) section.orientation = "landscape";
      section.pageWidthPx = length(0xb01f);
      section.pageHeightPx = length(0xb020);
      section.leftMarginPx = length(0xb021);
      section.rightMarginPx = length(0xb022);
      section.topMarginPx = margin(0x9023);
      section.bottomMarginPx = margin(0x9024);
      section.gutterPx = length(0xb025);
      section.rtlGutter = byteProperty(properties, 0x322a) === 1;
      section.gridCharSpace = property(properties, 0x7030)?.getInt32(0, true);
      const count = (unsigned(0x500b) ?? 0) + 1;
      if (count > 1 && count <= 44) {
        const equalWidth = byteProperty(properties, 0x3005) !== 0;
        const items: NonNullable<Section["columns"]>["items"] = [];
        if (!equalWidth) {
          for (const { code, operand } of properties) {
            if (code !== 0xf203 && code !== 0xf204) continue;
            const index = operand.getUint8(0);
            if (index >= count) continue;
            const item = items[index] ??= {};
            item[code === 0xf203 ? "widthPx" : "spacingPx"] = twipToPx(operand.getUint16(1, true));
          }
        }
        section.columns = { count, equalWidth, items, spacingPx: length(0x900c),
          separator: byteProperty(properties, 0x3019) === 1 };
      }
      section.headerFromEdgePx = length(0xb017);
      section.footerFromEdgePx = length(0xb018);
      section.titlePg = byteProperty(properties, 0x300a) === 1;
      section.breakType = BREAKS[byteProperty(properties, 0x3009) ?? 2] ?? "nextPage";
      section.pageNumFmt = PAGE_FORMATS[byteProperty(properties, 0x300e) ?? 0];
      if (byteProperty(properties, 0x3011) === 1) {
        section.pageNumStart = property(properties, 0x7044)?.getUint32(0, true) ?? unsigned(0x501c) ?? 0;
      }
      section.docGridType = ["default", "linesAndChars", "lines", "snapToChars"][unsigned(0x5032) ?? 0];
      section.linePitchPx = length(0x9031);
    }
    result.push({ start, section });
  }
  return result.length ? result : [{ start: 0, section: new Section() }];
}

export function readHeadersAndFooters(
  binary: BinaryWord,
  document: Document,
  readStory: (start: number, end: number, kind: "header" | "footer") => Document,
): void {
  const bytes = binary.table(DOC_TABLE.headers);
  if (!bytes.length || binary.headerLength === 0) return;
  const offsets = new Plc(bytes, 0);
  const base = binary.bodyLength + binary.footnoteLength;
  for (const [index, section] of document.sections.entries()) {
    for (const [slot, [kind, type]] of HEADER_FOOTER_SLOTS.entries()) {
      const storyIndex = 6 + index * 6 + slot; // Footnote and endnote separator stories precede section bands.
      if (storyIndex >= offsets.count) break;
      const start = offsets.position(storyIndex);
      const end = offsets.position(storyIndex + 1);
      if (start === end) continue;
      if (start > end || end > binary.headerLength) throw new Error(".doc 页眉页脚的文本范围无效");
      const story = readStory(base + start, base + end - 1, kind); // Exclude the guard paragraph mark.
      (kind === "header" ? section.headers : section.footers).set(type, story);
    }
  }
}
