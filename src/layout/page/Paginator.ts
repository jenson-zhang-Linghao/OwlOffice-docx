import { PageFlow } from "./PageFlow";
import { Line } from "../../model/line/Line";
import type { Paragraph } from "../../model/block/Paragraph";
import { flagOn } from "../../model/style/ParagraphAttrs";
import { paginateTableRows } from "./TablePagination";

export class Paginator {
  private pages = new PageFlow(Infinity);

  paginate(lines: Line[], pageHeight: number, pages = new PageFlow(Math.max(1, pageHeight))): Line[] {
    this.pages = pages;
    const result: Line[] = [];
    let y = 0;

    const remaining = () => pages.remaining(y);
    const skipToNextPage = () => { y = pages.next(y); };

    for (let index = 0; index < lines.length; index += 1) {
      const line = lines[index];
      if (!line.paragraph?.coverTemplate && result.at(-1)?.paragraph?.coverTemplate) {
        skipToNextPage();
      }
      if (line.type === "page") {
        line.top = y;
        line.height = pages.breakAdvance(y, result.at(-1)?.type === "page", line.startNode?.data.block?.charType === "column");
        line.fullHeight = line.height;
        result.push(line);
        y += line.height;
        continue;
      }
      if (line.type === "table") {
        y = this.splitTable(line, y, pages.heightAtY(y), result);
        y = pages.afterSection(line, y);
        continue;
      }

      if (flagOn(line.paragraph?.attrs.pageBreakBefore) && line.isFirst && y > 0) {
        y = pages.nextPaper(y);
      }
      if (flagOn(line.paragraph?.attrs.keepLines) && line.isFirst && !line.type) {
        const span = this.spanHeight(lines, index, this.suppressBefore(line, y));
        if (span <= pages.heightAtY(y) && remaining() < span && !this.pages.atTop(y)) {
          skipToNextPage();
        }
      }
      y = this.holdWithPrevious(line, y, pages.heightAtY(y), result);

      if (this.widowPushes(line, lines[index + 1], remaining(), pages.heightAtY(y))) {
        skipToNextPage();
      }

      // 页尾仅剩空分节标记时，允许舍去行框的额外留白，避免标记单独挤出一页。
      if (line.paragraph?.attrs.endsSection && line.isFirst && line.isLast && line.length === 1 &&
        line.startNode?.data.isEnterChar() && line.height > remaining() &&
        line.maxCharHeight + line.beforeHeight <= remaining() && line.paragraph.attrs.lineRule !== "exact") {
        line.height = line.fullHeight = remaining();
      }
      const needed = this.placeHeight(line, y);
      if (remaining() + 1e-7 < needed && !pages.atTop(y)) {
        if (this.isOrphan(line, result.at(-1), remaining())) {
          skipToNextPage();
          const prev = result.at(-1);
          if (prev) {
            prev.top = y;
            if (this.pages.atTop(y)) {
              this.stripBefore(prev);
            }
            y += prev.height;
          }
        } else {
          skipToNextPage();
        }
      }

      if (this.suppressBefore(line, y)) {
        this.stripBefore(line);
      }
      line.top = y;
      result.push(line);
      y += line.height;
      y = pages.afterSection(line, y);
    }
    return result;
  }

  private suppressBefore(line: Line, y: number): boolean {
    return this.pages.suppressBefore(y) && !flagOn(line.paragraph?.attrs.pageBreakBefore);
  }

  private placeHeight(line: Line, y: number): number {
    if (line.isFirst && this.suppressBefore(line, y)) {
      return line.height - line.beforeHeight;
    }
    return line.height;
  }

  private stripBefore(line: Line): void {
    if (!line.isFirst || line.beforeHeight <= 0 || line.type) {
      return;
    }
    line.height -= line.beforeHeight;
    line.fullHeight = line.height;
    line.beforeHeight = 0;
  }

  private spanHeight(lines: Line[], index: number, atTop: boolean): number {
    let sum = 0;
    const paragraph = lines[index]?.paragraph;
    for (let i = index; i < lines.length; i += 1) {
      const line = lines[i];
      if (line.paragraph !== paragraph || line.type) {
        break;
      }
      sum += i === index && atTop ? line.height - line.beforeHeight : line.height;
      if (line.isLast) {
        break;
      }
    }
    return sum;
  }

  /** 上一段要求与下段同页，而下一行放不下时，把上一段整段推到下一页。 */
  private holdWithPrevious(line: Line, y: number, pageHeight: number, result: Line[]): number {
    if (!line.isFirst || line.type || !Number.isFinite(pageHeight)) {
      return y;
    }
    const prev = result.at(-1);
    if (!prev?.isLast || prev.paragraph === line.paragraph || !flagOn(prev.paragraph?.attrs.keepNext)) {
      return y;
    }
    const start = paragraphStart(result, prev.paragraph);
    if (!start || this.pages.atTop(start.top)) {
      return y;
    }
    if (this.pages.index(start.top) !== this.pages.index(y)) {
      return y;
    }
    if (this.pages.remaining(y) >= this.placeHeight(line, y)) {
      return y;
    }
    const nextTop = this.pages.next(start.top);
    const shift = nextTop - start.top;
    for (let i = result.length - 1; i >= 0; i -= 1) {
      const item = result[i];
      if (item.paragraph !== prev.paragraph) {
        break;
      }
      item.top += shift;
    }
    const moved = paragraphStart(result, prev.paragraph);
    let dropped = 0;
    if (moved && this.pages.atTop(moved.top)) {
      dropped = moved.beforeHeight;
      this.stripBefore(moved);
      if (dropped > 0) {
        let seen = false;
        for (const item of result) {
          if (item.paragraph !== prev.paragraph) {
            continue;
          }
          if (!seen) {
            seen = true;
            continue;
          }
          item.top -= dropped;
        }
      }
    }
    return y + shift - dropped;
  }

  private widowPushes(line: Line, next: Line | undefined, rem: number, pageHeight: number): boolean {
    if (line.paragraph?.attrs.widowControl === "0") {
      return false;
    }
    if (!line.isFirst || line.isLast || !next || next.paragraph !== line.paragraph) {
      return false;
    }
    const pair = line.height + next.height;
    return rem >= line.height && rem < pair && rem < pageHeight;
  }

  private isOrphan(line: Line, prev: Line | undefined, rem: number): boolean {
    if (line.paragraph?.attrs.widowControl === "0") {
      return false;
    }
    if (!line.isLast || line.isFirst || !prev || prev.paragraph !== line.paragraph) {
      return false;
    }
    return rem < line.height;
  }

  private splitTable(line: Line, y: number, pageHeight: number, result: Line[]): number {
    const table = line.startNode?.data.table;
    const heights = table?.rowHeights ?? [];
    if (!table || heights.length === 0) {
      const rem = this.pages.remaining(y);
      if (line.height <= pageHeight && rem < line.height && rem < pageHeight) {
        y += rem;
      }
      line.top = y;
      line.tableRowFrom = 0;
      line.tableRowTo = table?.rows.length ?? 0;
      result.push(line);
      return y + line.height;
    }

    const laid = paginateTableRows(table, y, pageHeight, undefined, this.pages);
    for (const [index, slice] of laid.slices.entries()) {
      const copy = this.cloneTableLine(line, slice.from, slice.to, slice.height);
      copy.tableHeaderRows = slice.headerRows;
      copy.tableClipTop = slice.clipTop;
      copy.isFirst = slice.from === 0 && slice.clipTop <= 0;
      copy.isLast = index === laid.slices.length - 1;
      copy.top = slice.top;
      result.push(copy);
    }
    return laid.y;
  }

  private cloneTableLine(source: Line, from: number, to: number, height: number): Line {
    const line = new Line();
    line.startNode = source.startNode;
    line.length = source.length;
    line.paragraph = source.paragraph;
    line.isFirst = from === 0;
    line.isLast = true;
    line.type = "table";
    line.height = height;
    line.fullHeight = height;
    line.leftBlankWidth = source.leftBlankWidth;
    line.tableRowFrom = from;
    line.tableRowTo = to;
    return line;
  }
}

export function pageBreakAdvance(y: number, pageHeight: number, prevIsPage: boolean): number {
  return new PageFlow(Math.max(1, pageHeight)).breakAdvance(y, prevIsPage);
}

function paragraphStart(lines: Line[], paragraph: Paragraph | null): Line | undefined {
  let start: Line | undefined;
  for (let i = lines.length - 1; i >= 0; i -= 1) {
    if (lines[i].paragraph !== paragraph) {
      break;
    }
    start = lines[i];
  }
  return start;
}
