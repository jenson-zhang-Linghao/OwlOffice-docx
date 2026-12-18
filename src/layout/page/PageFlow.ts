import type { Line } from "../../model/line/Line";
import type { SectionBreak } from "../../model/document/PageLabel";

export function needsBlankPage(kind: SectionBreak, nextIndex: number): boolean {
  return (kind === "oddPage" && nextIndex % 2 === 1) || (kind === "evenPage" && nextIndex % 2 === 0);
}

/** 正文坐标按实际可用高度连续累加，纸张边距和屏幕页间距另算。 */
export class PageFlow {
  private starts = [0];

  constructor(readonly height: number, private readonly heightAt?: (index: number) => number, readonly columns = 1) {}

  start(index: number): number {
    if (index <= 0) return 0;
    if (!this.heightAt) return index * this.height;
    while (this.starts.length <= index) {
      const i = this.starts.length - 1;
      this.starts.push(this.starts[i] + Math.max(1, this.heightAt(i)));
    }
    return this.starts[index];
  }

  index(y: number): number {
    if (!Number.isFinite(y) || y <= 0) return 0;
    if (!this.heightAt) return Math.floor((y + 1e-7) / this.height);
    const target = y + 1e-7;
    while (this.starts.at(-1)! <= target) this.start(this.starts.length);
    let lo = 0, hi = this.starts.length - 1;
    while (lo + 1 < hi) {
      const mid = (lo + hi) >>> 1;
      if (this.starts[mid] <= target) lo = mid;
      else hi = mid;
    }
    return lo;
  }

  heightAtY(y: number): number {
    if (!this.heightAt) return this.height;
    const i = this.index(y);
    return this.start(i + 1) - this.start(i);
  }

  remaining(y: number): number {
    return this.start(this.index(y) + 1) - y;
  }

  atTop(y: number): boolean {
    return Number.isFinite(this.height) && y - this.start(this.index(y)) < 0.5;
  }

  /** 文档或独立分页节开头保留段前距，正文自然换页才省去。 */
  suppressBefore(y: number): boolean {
    return y > 0 && this.atTop(y);
  }

  next(y: number): number {
    if (!Number.isFinite(this.height)) return y;
    const i = this.index(y);
    return y <= this.start(i) + 1e-7 ? y : this.start(i + 1);
  }

  // Natural overflow advances one column. An explicit page break skips the remaining columns.
  nextPaper(y: number): number {
    if (!Number.isFinite(this.height)) return y;
    const i = this.index(y);
    return this.atTop(y) && i % this.columns === 0 ? y : this.start(i - i % this.columns + this.columns);
  }

  breakAdvance(y: number, previousBreak: boolean, column = false): number {
    if (column && this.columns > 1 && Number.isFinite(this.height)) return this.remaining(y);
    if (!column && this.columns > 1 && Number.isFinite(this.height)) {
      const i = this.index(y);
      return previousBreak ? this.start(i - i % this.columns + this.columns) - y : this.nextPaper(y) - y;
    }
    if (!Number.isFinite(this.height)) return 0;
    if (this.atTop(y) && !previousBreak) return 0;
    return this.remaining(y);
  }

  afterSection(line: Line, y: number): number {
    const kind = line.paragraph?.sectionBreak;
    if (!line.isLast || !kind || kind === "continuous" || line.type === "page" || !Number.isFinite(this.height)) return y;
    const next = this.next(y);
    const index = this.index(next);
    return needsBlankPage(kind, index) ? this.start(index + 1) : next;
  }
}
