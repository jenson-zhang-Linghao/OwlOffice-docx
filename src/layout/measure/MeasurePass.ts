import type { CharacterSpacingControl, Document } from "../../model/document/Document";
import type { Word } from "../../model/inline/Word";
import { isEastAsiaWord, isOpenPunChar } from "../classify/CharClass";
import { characterScaleOf, fontSizeOf, glyphSizeOf } from "./FontSpec";
import { measureAsianLayout } from "./AsianLayoutMetrics";
import { measureEnclosed } from "./EnclosedMetrics";
import { layoutMath } from "../../model/math/MathLayout";
import type { ITextMeasurer } from "./ITextMeasurer";

const COMPRESSIBLE_PUNCTUATION = new Set("、。，．：；？！“”‘’（）［］｛｝〈〉《》「」『』【】〔〕〖〗〘〙〚〛");

export class MeasurePass {
  run(document: Document, measurer: ITextMeasurer, spacing = document.characterSpacingControl): void {
    document.words.each((node) => {
      this.measureWord(node.data, measurer, spacing);
    });
  }

  runWords(words: Word[], measurer: ITextMeasurer, spacing?: CharacterSpacingControl): void {
    for (const word of words) {
      this.measureWord(word, measurer, spacing);
    }
  }

  measureWord(word: Word, measurer: ITextMeasurer, spacing?: CharacterSpacingControl): void {
    word.inkOffsetX = 0;
    word.allowLinePunctuationCompression = spacing === undefined;
    const style = word.getStyle();
    const full = fontSizeOf(style);
    const glyph = glyphSizeOf(style);
    if (word.kind === "drawing" && word.drawing) {
      if (word.block?.math) {
        const view = layoutMath(word.block.math, measurer, style);
        word.block.mathView = view;
        word.drawing.width = view.width;
        word.drawing.height = view.height;
      }
      word.width = word.drawing.width;
      word.height = word.drawing.height;
      word.spacingAfter = 0;
      word.kernedWidth = word.width;
      return;
    }
    if (word.kind === "table" || word.kind === "page") {
      word.width = 0;
      word.height = 0;
      word.spacingAfter = 0;
      word.kernedWidth = 0;
      return;
    }
    if (word.isEnterChar()) {
      word.width = 0;
      word.height = full;
      word.spacingAfter = 0;
      word.kernedWidth = 0;
      return;
    }
    if (word.block?.enclosed) {
      const metrics = measureEnclosed(word.char, word.block.enclosed, style, measurer);
      word.width = metrics.boxSize;
      word.height = metrics.boxSize;
      word.spacingAfter = 0;
      word.kernedWidth = metrics.boxSize;
      return;
    }
    if (word.block?.asianLayout) {
      const metrics = measureAsianLayout(word.char, word.block.asianLayout, style, measurer);
      word.width = metrics.width;
      word.height = full;
      word.spacingAfter = 0;
      word.kernedWidth = metrics.width;
      return;
    }
    const eastAsian = isEastAsiaWord(word.char, word.intChar);
    const scale = characterScaleOf(style);
    word.width = measurer.measure(word.char, style, word.intChar);
    if (eastAsian) {
      word.width = Math.max(word.width, glyph);
    }
    word.width *= scale;
    // Match Word's displayed advance for scaled full-width characters at 96 DPI.
    if (eastAsian && scale !== 1) {
      word.width = Math.max(1, Math.round(word.width));
    }
    if (spacing && spacing !== "doNotCompress") {
      const punctuation = COMPRESSIBLE_PUNCTUATION.has(word.char);
      const kana = spacing === "compressPunctuationAndJapaneseKana" && /[\p{Script=Hiragana}\p{Script=Katakana}]/u.test(word.char);
      if (punctuation || kana) {
        this.compressGlyph(word, measurer, glyph * scale, scale, punctuation);
      }
    }
    word.height = glyph;
    word.spacingAfter = 0;
    word.kernedWidth = word.width;
  }

  private compressGlyph(word: Word, measurer: ITextMeasurer, em: number, scale: number, punctuation: boolean): void {
    const bounds = measurer.inkBounds?.(word.char, word.getStyle(), word.intChar);
    if (!bounds && !punctuation) {
      return;
    }
    const left = (bounds?.left ?? 0) * scale;
    const right = (bounds?.right ?? 0) * scale;
    const advance = Math.min(word.width, Math.max(em / 2, right - left + em / 16));
    if (word.width - advance > 0.1) {
      const shift = isOpenPunChar(word.char) ? advance - word.width : 0;
      word.inkOffsetX = bounds ? Math.max(-left, Math.min(advance - right, shift)) : shift;
      word.width = advance;
    }
  }
}
