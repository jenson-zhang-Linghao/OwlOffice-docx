import type { Paragraph } from "../../model/block/Paragraph";
import type { Line } from "../../model/line/Line";
import type { Word } from "../../model/inline/Word";
import { flagOff } from "../../model/style/ParagraphAttrs";
import { resolveFontFamily } from "../../model/style/RunStyle";
import { outlineLabelWidth } from "../../model/style/OutlineLabel";
import { parseNumber, twipToPx } from "../../shared/units";
import { fontSizeOf } from "../measure/FontSpec";
import { DEFAULT_FONT_SIZE, INDENT_CHAR_WIDTH, LINE_HEIGHT_RATIO } from "../LayoutConstants";
import { EAST_ASIAN_LEADING, snappedLineMultiple } from "./FontGrid";
import { paragraphGridPitch } from "../LayoutConstraints";

// Use the document font's vertical metrics even if the browser paints a substitute.
const DENG_XIAN_LINE_HEIGHT_RATIO = (1659 + 475) / 2048 * EAST_ASIAN_LEADING;
const BAOLI_LINE_HEIGHT_RATIO = (1060 + 340) / 1000 * EAST_ASIAN_LEADING;
const FONT_LINE_HEIGHT_RATIOS = new Map([
  ["黑体", EAST_ASIAN_LEADING],
  ["simhei", EAST_ASIAN_LEADING],
  ["simsun", EAST_ASIAN_LEADING],
  ["nsimsun", EAST_ASIAN_LEADING],
  ["宋体", EAST_ASIAN_LEADING],
  ["新宋体", EAST_ASIAN_LEADING],
  ["dengxian", DENG_XIAN_LINE_HEIGHT_RATIO],
  ["等线", DENG_XIAN_LINE_HEIGHT_RATIO],
  ["baoli sc", BAOLI_LINE_HEIGHT_RATIO],
  ["baoli tc", BAOLI_LINE_HEIGHT_RATIO],
  ["报隶-简", BAOLI_LINE_HEIGHT_RATIO],
  ["报隶-繁", BAOLI_LINE_HEIGHT_RATIO],
  ["報隸-簡", BAOLI_LINE_HEIGHT_RATIO],
  ["報隸-繁", BAOLI_LINE_HEIGHT_RATIO],
]);

export function indentUnit(word: Word | null | undefined): number {
  const size = word ? fontSizeOf(word.getStyle()) : 0;
  return size > 0 ? size : INDENT_CHAR_WIDTH;
}

export class LineMetrics {
  gridPitchPx?: number;
  sectionGridPitches?: readonly (number | undefined)[];

  leftBlank(paragraph: Paragraph | null, isFirst: boolean, firstWord: Word | null): number {
    if (!paragraph) {
      return 0;
    }
    const unit = indentUnit(firstWord);
    const { leftChars, leftTwip, hangingChars, hangingTwip } = paragraph.attrs;
    const left = sideIndent(leftChars, leftTwip, paragraph.documentIndentFontSizePx ?? unit);
    const hanging = sideIndent(hangingChars, hangingTwip, unit);
    if (paragraph.documentIndentFontSizePx != null && leftChars && hangingChars && hanging > 0) {
      // Word measures the first-line origin in default characters and the hang in paragraph characters.
      return isFirst ? left : left + hanging;
    }
    if (!isFirst) {
      return left;
    }
    if (hanging > 0) {
      return left - hanging;
    }
    const firstLine = sideIndent(paragraph.attrs.firstLineChars, paragraph.attrs.firstLineTwip, unit);
    return left + firstLine;
  }

  /** 编号画在悬挂区里，正文和后续行对齐。悬挂不够时才把首行再往右推。 */
  textStartWithLabel(paragraph: Paragraph | null, word: Word, firstLineLeft: number, label: string): number {
    const body = this.leftBlank(paragraph, false, word);
    const need = outlineLabelWidth(label, word.height || DEFAULT_FONT_SIZE) + 6;
    const gutter = body - firstLineLeft;
    if (gutter >= need) {
      return body;
    }
    return body + (need - Math.max(0, gutter));
  }

  rightBlank(paragraph: Paragraph | null, firstWord: Word | null = null): number {
    if (!paragraph) {
      return 0;
    }
    return sideIndent(paragraph.attrs.rightChars, paragraph.attrs.rightTwip, indentUnit(firstWord));
  }

  snapsToGrid(paragraph: Paragraph | null): boolean {
    return !flagOff(paragraph?.attrs.snapToGrid) && this.pitch(paragraph) > 0;
  }

  lineHeight(paragraph: Paragraph | null, maxFontSize: number, naturalHeight?: number): number {
    const size = maxFontSize > 0 ? maxFontSize : DEFAULT_FONT_SIZE;
    const single = naturalHeight ?? size * LINE_HEIGHT_RATIO;
    const attrs = paragraph?.attrs;
    const line = parseNumber(attrs?.line);
    const rule = attrs?.lineRule;
    const autoRule = rule == null || rule === "" || rule === "auto";
    const multiple = autoRule && line != null && line > 0 ? line / 240 : 1;
    const fromTwip = line != null && line > 0 ? twipToPx(line) : 0;
    const pitch = autoRule && !flagOff(attrs?.snapToGrid) ? this.pitch(paragraph) : 0;
    const auto = pitch > 0 ? pitch * snappedLineMultiple(multiple, size, pitch) : single * multiple;

    if (rule === "exact") {
      return fromTwip > 0 ? fromTwip : auto;
    }
    if (rule === "atLeast" && fromTwip > 0) {
      return Math.max(fromTwip, single);
    }
    return auto;
  }

  // 行内对象的尺寸已是实际绘制高度，不能再乘以字体的升降部系数。
  private inlineHeight(paragraph: Paragraph | null, height: number, leading: number): number {
    const rule = paragraph?.attrs.lineRule;
    const pitch = (!rule || rule === "auto") && this.snapsToGrid(paragraph) ? this.pitch(paragraph) : 0;
    if (pitch) return Math.ceil(height / pitch - 1e-9) * pitch;
    // Auto line spacing outside the document grid still reserves the surrounding
    // text leading. The picture itself is never multiplied by the line spacing.
    return height > 0 && (!rule || rule === "auto") ? height + Math.max(0, leading) : height;
  }

  estimateWordHeight(word: Word, before: number): number {
    const size = wordSize(word);
    const content = this.lineHeight(word.paragraph, size, naturalWordHeight(word, size));
    const image = word.kind === "drawing" ? this.inlineHeight(word.paragraph, word.drawing?.height ?? 0, content - size) : 0;
    return word.paragraph?.attrs.lineRule === "exact" ? content + before : Math.max(content, image, size) + before;
  }

  applyHeights(line: Line, before?: number): void {
    let maxSize = 0;
    let naturalHeight = 0;
    let drawingHeight = 0;
    let node = line.startNode;
    for (let i = 0; i < line.length && node; i += 1, node = node.next) {
      const word = node.data;
      const size = wordSize(word);
      if (word.kind === "drawing") drawingHeight = Math.max(drawingHeight, word.drawing?.height ?? 0);
      maxSize = Math.max(maxSize, size);
      naturalHeight = Math.max(naturalHeight, naturalWordHeight(word, size));
    }
    const textHeight = maxSize || DEFAULT_FONT_SIZE;
    const glyphHeight = Math.max(textHeight, drawingHeight);
    const content = this.lineHeight(line.paragraph, textHeight, naturalHeight || undefined);
    const box = line.paragraph?.attrs.lineRule === "exact" ? content : Math.max(content, glyphHeight, this.inlineHeight(line.paragraph, drawingHeight, content - textHeight));
    line.maxCharHeight = glyphHeight;
    line.contentOffsetY = this.contentOffset(box, glyphHeight, line.paragraph?.attrs.textAlignment);
    line.boxHeight = box;
    this.restoreSpacing(line, before);
  }

  restoreSpacing(line: Line, before?: number): void {
    if (line.boxHeight === undefined) return;
    line.beforeHeight = before ?? this.beforeHeight(line.paragraph, line.isFirst);
    line.afterHeight = this.afterHeight(line.paragraph, line.isLast);
    line.height = line.boxHeight + line.beforeHeight + line.afterHeight;
    line.fullHeight = line.height;
  }

  /** auto/baseline/top 贴着行框上沿；center 居中；bottom 贴底。字高出框时从下边裁。 */
  contentOffset(boxHeight: number, glyphHeight: number, align: string | undefined): number {
    if (boxHeight <= 0) {
      return 0;
    }
    if (align === "center") {
      return glyphHeight <= boxHeight ? (boxHeight - glyphHeight) / 2 : 0;
    }
    if (align === "bottom") {
      return boxHeight - glyphHeight;
    }
    return 0;
  }

  beforeHeight(paragraph: Paragraph | null, isFirst: boolean): number {
    if (!isFirst || !paragraph) {
      return 0;
    }
    return this.blockSpacing(paragraph, "before");
  }

  afterHeight(paragraph: Paragraph | null, isLast: boolean): number {
    if (!isLast || !paragraph) {
      return 0;
    }
    return this.blockSpacing(paragraph, "after");
  }

  /** 两段之间取 max(上 after, 下 before)；同样式 contextualSpacing 则清零。 */
  collapseAdjacent(lines: Line[]): void {
    for (let i = 1; i < lines.length; i += 1) {
      const prev = lines[i - 1];
      const curr = lines[i];
      if (prev.type || curr.type || !prev.isLast || !curr.isFirst) {
        continue;
      }
      if (!prev.paragraph || !curr.paragraph || prev.paragraph === curr.paragraph) {
        continue;
      }
      const gap = this.collapsedGap(prev.paragraph, curr.paragraph, prev.afterHeight, curr.beforeHeight);
      prev.height -= prev.afterHeight;
      prev.afterHeight = 0;
      prev.fullHeight = prev.height;
      curr.height += gap - curr.beforeHeight;
      curr.beforeHeight = gap;
      curr.fullHeight = curr.height;
    }
  }

  collapsedGap(prev: Paragraph, next: Paragraph, afterPx: number, beforePx: number): number {
    if (this.sameStyle(prev, next) && (this.hasContextual(prev) || this.hasContextual(next))) {
      return 0;
    }
    return Math.max(afterPx, beforePx);
  }

  private sameStyle(a: Paragraph, b: Paragraph): boolean {
    const key = (paragraph: Paragraph) => paragraph.attrs.styleId || paragraph.attrs.resolvedStyleId || "";
    return key(a) === key(b);
  }

  private hasContextual(paragraph: Paragraph): boolean {
    const value = paragraph.attrs.contextualSpacing;
    return value != null && !flagOff(value);
  }

  private blockSpacing(paragraph: Paragraph, side: "before" | "after"): number {
    const attrs = paragraph.attrs;
    const auto = side === "before" ? attrs.beforeAutospacing : attrs.afterAutospacing;
    if (auto != null && !flagOff(auto)) {
      return this.lineUnitPx(paragraph);
    }
    const lines = side === "before" ? attrs.beforeLines : attrs.afterLines;
    const lineCount = parseNumber(lines);
    if (lineCount != null) {
      return (Math.max(0, lineCount) / 100) * this.lineUnitPx(paragraph);
    }
    const twipish = side === "before" ? attrs.before : attrs.after;
    const abs = parseNumber(twipish);
    if (abs != null && abs > 0) {
      return twipToPx(abs);
    }
    return 0;
  }

  /** 段前/段后「行」单位：有网格用 linePitch，否则用默认单倍行高。 */
  private lineUnitPx(paragraph: Paragraph): number {
    return this.pitch(paragraph) || DEFAULT_FONT_SIZE * LINE_HEIGHT_RATIO;
  }

  private pitch(paragraph: Paragraph | null): number {
    return paragraphGridPitch({ linePitchPx: this.gridPitchPx, sectionGridPitches: this.sectionGridPitches }, paragraph) ?? 0;
  }
}

function wordSize(word: Word): number {
  return word.kind === "drawing" && word.drawing
    ? fontSizeOf(word.block?.style)
    : Math.max(fontSizeOf(word.block?.style), word.height);
}

function naturalWordHeight(word: Word, size: number): number {
  const style = word.kind === "text" ? word.block?.style : undefined;
  const drawingFont = word.kind === "drawing" ? word.block?.style.wEastAsia : undefined;
  const family = (drawingFont ?? (style ? resolveFontFamily(style, word.intChar) : "")).toLowerCase();
  return size * (FONT_LINE_HEIGHT_RATIOS.get(family) ?? LINE_HEIGHT_RATIO);
}

function sideIndent(chars: number | undefined, twip: number | undefined, unit: number): number {
  if (chars != null && chars !== 0) {
    return (chars / 100) * unit;
  }
  if (twip != null && twip !== 0) {
    return twipToPx(twip);
  }
  return 0;
}
