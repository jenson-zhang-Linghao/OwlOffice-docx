import type { Document } from "../../model/document/Document";
import type { Word } from "../../model/inline/Word";
import { flagOff } from "../../model/style/ParagraphAttrs";
import { Line } from "../../model/line/Line";
import { isAsciiDigit, isEastAsiaWord, isLatinLetter } from "../classify/CharClass";
import type { ITextMeasurer } from "./ITextMeasurer";
import { halfPointToPx } from "../../shared/units";
import { characterScaleOf, fontSizeOf } from "./FontSpec";
import { MIX_GAP_RATIO } from "../LayoutConstants";

/**
 * 汉字和西文、汉字和数字相邻时，加大约四分之一个汉字的空隙。
 * 空隙记在前一个字上，换行后由排版把行尾那一份去掉。
 */
export class MixSpacing {
  apply(document: Document, measurer?: ITextMeasurer): void {
    this.applyWords(document.words.toArray(), measurer);
  }

  applyWords(words: Word[], measurer?: ITextMeasurer): void {
    for (const word of words) {
      if (word.spacingAfter !== 0) {
        word.kernedWidth = Math.max(0, word.kernedWidth - word.spacingAfter);
        word.spacingAfter = 0;
      }
    }
    let previous: Word | null = null;
    for (const word of words) {
      if (word.kind !== "text" || word.isEnterChar()) {
        previous = null;
        continue;
      }
      if (previous && previous.paragraph === word.paragraph) {
        const gap = this.gapOf(previous, word) || this.pairAdjustment(previous, word, measurer);
        if (gap !== 0) {
          previous.kernedWidth += gap;
          previous.spacingAfter = gap;
        }
      }
      previous = word;
    }
  }

  private pairAdjustment(left: Word, right: Word, measurer?: ITextMeasurer): number {
    if (!measurer?.kerning || !left.block?.style.kerningHalfPoint || !right.block?.style.kerningHalfPoint ||
      left.block.enclosed || right.block.enclosed || left.block.asianLayout || right.block.asianLayout ||
      !isLatinLetter(left.char, left.intChar) || !isLatinLetter(right.char, right.intChar)) return 0;
    const a = left.getStyle()!;
    const b = right.getStyle()!;
    const size = fontSizeOf(a);
    if (size !== fontSizeOf(b) || a.fontFamily !== b.fontFamily || !!a.bold !== !!b.bold ||
      !!a.italic !== !!b.italic || !!a.smallCaps !== !!b.smallCaps || a.vertAlign !== b.vertAlign ||
      characterScaleOf(a) !== characterScaleOf(b) ||
      size < halfPointToPx(Math.max(a.kerningHalfPoint!, b.kerningHalfPoint!))) return 0;
    const delta = measurer.kerning(left.char + right.char, a, left.intChar, left.useDocxFontFallback);
    return Number.isFinite(delta) ? Math.max(-left.width, delta * characterScaleOf(a)) : 0;
  }

  private gapOf(left: Word, right: Word): number {
    const attrs = (left.paragraph ?? right.paragraph)?.attrs;
    const de = !flagOff(attrs?.autoSpaceDE);
    const dn = !flagOff(attrs?.autoSpaceDN);
    const leftKind = kindOf(left);
    const rightKind = kindOf(right);
    const latinGap = de && ((leftKind === "ea" && rightKind === "latin") || (leftKind === "latin" && rightKind === "ea"));
    const numberGap = dn && ((leftKind === "ea" && rightKind === "number") || (leftKind === "number" && rightKind === "ea"));
    if (!latinGap && !numberGap) {
      return 0;
    }
    const east = leftKind === "ea" ? left : right;
    return fontSizeOf(east.getStyle()) * MIX_GAP_RATIO;
  }
}

/** 行末没有相邻字符，移除混排间距或字偶距。 */
export function trimLineEndGap(line: Line): void {
  let node = line.startNode;
  let last: Word | null = null;
  for (let i = 0; i < line.length; i += 1) {
    if (!node) {
      break;
    }
    last = node.data;
    node = node.next;
  }
  if (!last || last.spacingAfter === 0) {
    return;
  }
  last.kernedWidth = Math.max(0, last.kernedWidth - last.spacingAfter);
  line.width = Math.max(0, line.width - last.spacingAfter);
  last.spacingAfter = 0;
}

function kindOf(word: Word): "ea" | "latin" | "number" | "other" {
  if (isEastAsiaWord(word.char, word.intChar) && !/\p{P}/u.test(word.char)) {
    return "ea";
  }
  if (isLatinLetter(word.char, word.intChar)) {
    return "latin";
  }
  if (isAsciiDigit(word.char, word.intChar)) {
    return "number";
  }
  return "other";
}
