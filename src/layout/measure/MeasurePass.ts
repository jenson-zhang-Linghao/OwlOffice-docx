import type { CharacterSpacingControl, Document } from "../../model/document/Document";
import type { Word } from "../../model/inline/Word";
import { isEastAsiaWord, isOpenPunChar } from "../classify/CharClass";
import { characterScaleOf, fontSizeOf, glyphSizeOf } from "./FontSpec";
import { measureAsianLayout } from "./AsianLayoutMetrics";
import { twipToPx } from "../../shared/units";
import { measureEnclosed } from "./EnclosedMetrics";
import { layoutMath } from "../../model/math/MathLayout";
import type { ITextMeasurer } from "./ITextMeasurer";

const DOCX_CLOSING_PUNCTUATION = new Set("，。、．：；！？）］｝〉》」』】〕〗〙〛");
const EAST_ASIAN_QUOTES = new Set("“”‘’");
const COMPRESSIBLE_PUNCTUATION = new Set("、。，．：；？！“”‘’（）［］｛｝〈〉《》「」『』【】〔〕〖〗〘〙〚〛");

export class MeasurePass {
  run(document: Document, measurer: ITextMeasurer, spacing = document.characterSpacingControl,
    balanceSpaceWidth = document.balanceSpaceWidth): void {
    document.words.each((node) => {
      this.measureWord(node.data, measurer, spacing, document.fitDocxCellPunctuation, balanceSpaceWidth);
    });
  }

  runWords(words: Word[], measurer: ITextMeasurer, spacing?: CharacterSpacingControl, docxCell = false, balanceSpaceWidth = false): void {
    for (const word of words) {
      this.measureWord(word, measurer, spacing, docxCell, balanceSpaceWidth);
    }
  }

  measureWord(word: Word, measurer: ITextMeasurer, spacing?: CharacterSpacingControl, docxCell = false, balanceSpaceWidth = false): void {
    word.inkOffsetX = 0;
    word.punctuationFitRoom = 0;
    word.useDocxFontFallback = docxCell;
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
    if (word.isEnterChar() || word.char === "\u00ad") {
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
    word.width = balanceSpaceWidth && word.char === " " && style?.wHint === "eastAsia"
      ? glyph / 2
      : measurer.measure(word.char, style, word.intChar, docxCell);
    const quote = docxCell && style?.wHint === "eastAsia" && EAST_ASIAN_QUOTES.has(word.char);
    const han = docxCell && style?.wEastAsia && /\p{Script=Han}/u.test(word.char);
    if (han && scale === 1 && Math.abs(word.width - glyph) <= glyph / 8) {
      word.width = glyph;
    } else if (eastAsian || quote) {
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
      const align = word.paragraph?.attrs.textAlign;
      const fitInLine = align === "both" || align === "justify";
      if (punctuation && fitInLine) {
        if (!docxCell && scale === 1 && isOpenPunChar(word.char)) {
          const left = measurer.inkBounds?.(word.char, style, word.intChar, docxCell)?.left;
          if (left !== undefined) {
            word.punctuationFitRoom = Math.max(0, Math.min(glyph / 2, left - glyph / 16));
          }
        } else if (scale === 1 && DOCX_CLOSING_PUNCTUATION.has(word.char)) {
          const right = measurer.inkBounds?.(word.char, style, word.intChar, docxCell)?.right;
          if (right !== undefined) {
            word.punctuationFitRoom = Math.max(0, word.width - Math.max(glyph * (docxCell ? .75 : .5), right + glyph / 16));
          }
        }
      } else if (punctuation || kana) {
        this.compressGlyph(word, measurer, glyph * scale, scale, punctuation);
      }
    }
    word.width = Math.max(0, word.width + twipToPx(style?.characterSpacingTwip ?? 0));
    word.height = glyph;
    word.spacingAfter = 0;
    word.kernedWidth = word.width;
  }

  private compressGlyph(word: Word, measurer: ITextMeasurer, em: number, scale: number, punctuation: boolean): void {
    const bounds = measurer.inkBounds?.(word.char, word.getStyle(), word.intChar, word.useDocxFontFallback);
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
