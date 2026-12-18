import { flagOff } from "../../model/style/ParagraphAttrs";
import { Line } from "../../model/line/Line";
import type { LinkedNode } from "../../model/list/LinkedList";
import type { Word } from "../../model/inline/Word";
import { tocPageLabel, tocPageRight } from "../../model/toc/Toc";
import type { ITextMeasurer } from "../measure/ITextMeasurer";
import { LayoutToken, gluedLastIndex, gluedWidth, keepClosingMark } from "../token/LayoutToken";
import { LineMetrics } from "./LineMetrics";
import { LinePositioner } from "./LinePositioner";
import { PunctCompressor, type PunctuationMode } from "./PunctCompressor";

export class LineBreaker {
  private readonly metrics = new LineMetrics();
  private readonly compressor = new PunctCompressor();
  private readonly positioner = new LinePositioner();

  setGridPitch(px?: number, sectionPitches?: readonly (number | undefined)[]): void {
    this.metrics.gridPitchPx = px;
    this.metrics.sectionGridPitches = sectionPitches;
  }

  setDefaultTab(px?: number, decimalSymbol?: string): void {
    this.positioner.setDefaultTab(px, decimalSymbol);
  }

  break(tokens: LayoutToken[], contentWidth: number, mode: PunctuationMode, measurer: ITextMeasurer, widths?: readonly number[]): Line[] {
    const lines: Line[] = [];
    if (tokens.length === 0) {
      return lines;
    }

    const state: { line: Line | null } = { line: null };

    const commit = () => {
      const currentLine = state.line;
      if (!currentLine || (currentLine.length === 0 && !currentLine.startNode)) {
        state.line = null;
        return;
      }
      const last = currentLine.getLastNode();
      const next = last?.next;
      currentLine.isLast = !next || next.data.paragraph !== currentLine.paragraph;
      this.metrics.applyHeights(currentLine);
      this.positioner.place(currentLine, currentLine.contentWidth);
      lines.push(currentLine);
      state.line = null;
    };

    const open = (token: LayoutToken) => {
      const prev = lines.at(-1);
      const isFirst = !prev || prev.paragraph !== token.start.data.paragraph || prev.isLast;
      state.line = this.startLine(token, isFirst, widths?.[lines.length] ?? contentWidth, measurer);
      return state.line;
    };

    const current = (token: LayoutToken) => state.line ?? open(token);

    for (let i = 0; i < tokens.length; i += 1) {
      const token = tokens[i];
      if (token.kind === "break") {
        const target = current(token);
        this.append(target, token);
        commit();
        continue;
      }
      if (token.kind === "page" || token.kind === "table") {
        if (state.line && state.line.length > 0) {
          commit();
        }
        const special = open(token);
        this.append(special, token);
        special.type = token.kind;
        commit();
        continue;
      }

      const target = current(token);
      const available = this.available(target, target.contentWidth);
      const align = target.paragraph?.attrs.textAlign;
      const fitInLine = mode !== "off" && (align === "both" || align === "justify");
      const kinsoku = !flagOff(target.paragraph?.attrs.kinsoku);
      // 正文允许一个行末标点悬挂。受限单元格和关闭悬挂的段落保留行首禁则。
      const keepClosing = fitInLine && kinsoku && (mode === "cell" || keepClosingMark(tokens, i, available - target.width));
      const last = gluedLastIndex(tokens, i, keepClosing);
      const groupWidth = gluedWidth(tokens, i, last, mode === "body");
      const need = target.width + groupWidth - available;

      if (target.length > 0 && need > 1e-6) {
        const pending = fitInLine ? tokens.slice(i, last + 1) : undefined;
        if (this.compressor.tryCompress(target, need, kinsoku, pending, mode)) {
          this.append(target, token);
          continue;
        }
        if (token.canOverflow && !target.overflowPun && (mode !== "cell" || !fitInLine || !kinsoku)) {
          this.append(target, token);
          target.overflowPun = true;
          continue;
        }
        commit();
        this.placeToken(open(token), token, open, commit);
        continue;
      }

      if (target.length === 0 && token.width > available && token.length > 1) {
        this.placeToken(target, token, open, commit);
        continue;
      }

      this.append(target, token);
    }

    if (state.line && (state.line.length > 0 || lines.length === 0)) {
      commit();
    }
    this.metrics.collapseAdjacent(lines);
    return lines;
  }

  collapseAdjacent(lines: Line[]): void {
    this.metrics.collapseAdjacent(lines);
  }

  /** 下一次分页从原有行框和段落属性开始，不能沿用上次合并或去掉的段间距。 */
  restoreSpacing(line: Line): void {
    this.metrics.restoreSpacing(line);
  }

  private startLine(token: LayoutToken, isFirst: boolean, contentWidth: number, measurer: ITextMeasurer): Line {
    const line = new Line();
    line.contentWidth = contentWidth;
    line.startNode = token.start;
    line.paragraph = token.start.data.paragraph;
    line.isFirst = isFirst;
    const word = token.start.data;
    line.leftBlankWidth = this.metrics.leftBlank(line.paragraph, isFirst, word);
    line.rightBlankWidth = this.metrics.rightBlank(line.paragraph, word);
    const toc = line.paragraph?.toc;
    if (line.paragraph && toc?.role === "entry" && !toc.omitPage) {
      const right = tocPageRight(line.paragraph, contentWidth);
      const label = tocPageLabel(toc);
      const measured = toc.preserveCachedPage || label.length >= 3 ? label : "000";
      const pageWidth = measurer.measure(measured, toc.pageStyle ?? word.getStyle(), 0x30);
      line.rightBlankWidth = Math.max(line.rightBlankWidth, contentWidth - right + pageWidth + 4);
    }
    if (isFirst) {
      const label = line.paragraph?.attrs.titleSerial?.label ?? "";
      if (label) {
        line.outlineLabel = label;
        line.leftBlankWidth = this.metrics.textStartWithLabel(line.paragraph, word, line.leftBlankWidth, label);
      }
    }
    return line;
  }

  private available(line: Line, contentWidth: number): number {
    return Math.max(24, contentWidth - line.leftBlankWidth - line.rightBlankWidth);
  }

  /** 词比行宽时按字切开，避免第二行起整串数字/英文画出纸外。 */
  private placeToken(
    line: Line,
    token: LayoutToken,
    open: (token: LayoutToken) => Line,
    commit: () => void,
  ): void {
    let remaining: LayoutToken | null = token;
    let target = line;
    while (remaining) {
      const room = this.available(target, target.contentWidth) - target.width;
      if (remaining.width <= room || remaining.length <= 1) {
        this.append(target, remaining);
        return;
      }
      const fit = this.fitLength(remaining, room);
      if (fit <= 0) {
        if (target.length > 0) {
          commit();
          target = open(remaining);
          continue;
        }
        this.append(target, this.slice(remaining, 1));
        remaining = this.rest(remaining, 1);
        if (remaining) {
          commit();
          target = open(remaining);
        }
        continue;
      }
      this.append(target, this.slice(remaining, fit));
      remaining = this.rest(remaining, fit);
      if (remaining) {
        commit();
        target = open(remaining);
      }
    }
  }

  private fitLength(token: LayoutToken, room: number): number {
    let used = 0;
    let count = 0;
    let node: LinkedNode<Word> | null = token.start;
    for (let i = 0; i < token.length && node; i += 1) {
      const width = node.data.kernedWidth;
      if (count > 0 && used + width - node.data.spacingAfter > room) {
        break;
      }
      used += width;
      count += 1;
      node = node.next;
    }
    return count;
  }

  private slice(token: LayoutToken, length: number): LayoutToken {
    const part = new LayoutToken(token.start);
    part.kind = token.kind;
    part.length = length;
    part.width = this.widthOf(token.start, length);
    return part;
  }

  private rest(token: LayoutToken, skip: number): LayoutToken | null {
    if (skip >= token.length) {
      return null;
    }
    let node: LinkedNode<Word> | null = token.start;
    for (let i = 0; i < skip; i += 1) {
      node = node?.next ?? null;
    }
    if (!node) {
      return null;
    }
    const part = new LayoutToken(node);
    part.kind = token.kind;
    part.length = token.length - skip;
    part.width = this.widthOf(node, part.length);
    return part;
  }

  private widthOf(start: LinkedNode<Word>, length: number): number {
    let width = 0;
    let node: LinkedNode<Word> | null = start;
    for (let i = 0; i < length && node; i += 1) {
      width += node.data.kernedWidth;
      node = node.next;
    }
    return width;
  }

  private append(line: Line, token: LayoutToken): void {
    if (!line.startNode) {
      line.startNode = token.start;
      line.paragraph = token.start.data.paragraph;
    }
    line.length += token.length;
    line.width += token.width;
  }

}
