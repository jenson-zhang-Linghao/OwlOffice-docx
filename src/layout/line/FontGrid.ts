import type { Document } from "../../model/document/Document";
import type { Word } from "../../model/inline/Word";
import { flagOff } from "../../model/style/ParagraphAttrs";
import { ptToPx } from "../../shared/units";
import { isEastAsiaWord } from "../classify/CharClass";
import type { Section } from "../../model/document/Section";

export const EAST_ASIAN_LEADING = 83 / 64;

export function sectionGridPitch(section: Section | undefined): number | undefined {
  return section?.docGridType === "lines" || section?.docGridType === "linesAndChars" || section?.docGridType === "snapToChars"
    ? section.linePitchPx
    : undefined;
}

/** 字号在文档网格上至少占几行。大于段倍数时，1.5 倍行距不会生效。 */
export function fontGridRows(fontSizePx: number, gridPitchPx: number): number {
  if (gridPitchPx <= 0) {
    return 1;
  }
  return Math.max(1, Math.ceil((fontSizePx * EAST_ASIAN_LEADING) / gridPitchPx - 1e-9));
}

export function snappedLineMultiple(lineMultiple: number, fontSizePx: number, gridPitchPx: number): number {
  return Math.max(lineMultiple, fontGridRows(fontSizePx, gridPitchPx));
}

export function normalSize(doc: Document): number {
  const sheet = doc.styles;
  const style = sheet.getResolved(sheet.defaultParagraphStyleId ?? "Normal").runStyle;
  return style.fontSizePx ?? sheet.docDefaultRun.fontSizePx ?? ptToPx(11);
}

export function characterPitch(section: Section | undefined, base: number): number | undefined {
  if (section?.docGridType !== "linesAndChars" && section?.docGridType !== "snapToChars") return;
  return Math.max(1, base + ptToPx((section.gridCharSpace ?? 0) / 4096));
}

/** Apply the signed grid adjustment after measuring glyphs, before tokenization. */
export function applyCharacterGrid(doc: Document, words?: Word[]): void {
  if (doc.kind !== "body" || !doc.sections.some(s => s.docGridType === "linesAndChars" || s.docGridType === "snapToChars")) return;
  const base = normalSize(doc);
  const grids = doc.sections.map(s => ({
    pitch: characterPitch(s, base), snap: s.docGridType === "snapToChars",
    delta: ptToPx((s.gridCharSpace ?? 0) / 4096),
  }));
  const apply = (word: Word) => {
    const grid = grids[word.paragraph?.sectionIndex ?? 0];
    if (!grid?.pitch || word.kind !== "text" || !word.width || flagOff(word.paragraph?.attrs.snapToGrid) ||
      word.char === "\t" || word.isEnterChar() || word.block?.field || word.block?.enclosed || word.block?.asianLayout) return;
    if (grid.snap) {
      if (!isEastAsiaWord(word.char, word.intChar)) return;
      const cells = Math.max(1, Math.round(word.width / base));
      word.inkOffsetX += (cells * grid.pitch - word.width) / 2;
      word.width = cells * grid.pitch;
      word.punctuationFitRoom = 0;
      word.allowLinePunctuationCompression = false;
    } else {
      word.width = Math.max(1, word.width + grid.delta);
    }
    word.kernedWidth = word.width;
  };
  if (words) words.forEach(apply);
  else doc.words.each(node => { apply(node.data); });
}
