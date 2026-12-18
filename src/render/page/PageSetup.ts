import type { Section } from "../../model/document/Section";
import { sectionGridPitch } from "../../layout/line/FontGrid";
import type { CharacterSpacingControl } from "../../model/document/Document";

export interface PageSetupInit {
  width?: number;
  height?: number;
  leftMargin?: number;
  rightMargin?: number;
  /** 正文上边距（历史字段名，对应 w:pgMar@w:top，可为负）。 */
  headerHeight?: number;
  /** 正文下边距（历史字段名，对应 w:pgMar@w:bottom，可为负）。 */
  footerHeight?: number;
  /** 纸顶到页眉顶，对应 w:pgMar@w:header。 */
  headerFromEdge?: number;
  /** 纸底到页脚底，对应 w:pgMar@w:footer。 */
  footerFromEdge?: number;
  /** 本页所用页眉的实际高度。 */
  headerExtent?: number;
  /** 本页所用页脚的实际高度。 */
  footerExtent?: number;
  pageGap?: number;
  linePitchPx?: number;
  adjustLineHeightInTable?: boolean;
  balanceSpaceWidth?: boolean;
  characterSpacingControl?: CharacterSpacingControl;
  defaultTabStopTwip?: number;
  decimalSymbol?: string;
}

/** 页面几何，单位 CSS 像素。默认 A4 @ 96dpi。 */
export class PageSetup {
  /** 逐页结果只存于工作区根设置，子页不再递归。 */
  columnRules?: number[];
  gridBands?: { top: number; bottom: number; x?: number; y?: number;
    columns?: { offsets: number[]; widths: number[] } }[];
  columnBands?: { top: number; bottom: number; rules: number[] }[];
  pages: { setup: PageSetup; storyTop: number; paperTop: number; blank: boolean }[] = [];
  bandExtent?: (section: number, pageInSection: number) => { header: number; footer: number };
  width: number;
  height: number;
  leftMargin: number;
  rightMargin: number;
  headerHeight: number;
  footerHeight: number;
  headerFromEdge: number;
  footerFromEdge: number;
  headerExtent: number;
  footerExtent: number;
  pageGap: number;
  linePitchPx?: number;
  adjustLineHeightInTable?: boolean;
  balanceSpaceWidth?: boolean;
  characterSpacingControl?: CharacterSpacingControl;
  defaultTabStopTwip?: number;
  decimalSymbol?: string;

  constructor(init: PageSetupInit = {}) {
    this.width = init.width ?? Math.round(8.27 * 96);
    this.height = init.height ?? Math.round(11.69 * 96);
    this.leftMargin = init.leftMargin ?? 96;
    this.rightMargin = init.rightMargin ?? 96;
    this.headerHeight = init.headerHeight ?? 96;
    this.footerHeight = init.footerHeight ?? 96;
    this.headerFromEdge = init.headerFromEdge ?? 0;
    this.footerFromEdge = init.footerFromEdge ?? 0;
    this.headerExtent = init.headerExtent ?? 0;
    this.footerExtent = init.footerExtent ?? 0;
    this.pageGap = init.pageGap ?? 24;
    this.linePitchPx = init.linePitchPx;
    this.adjustLineHeightInTable = init.adjustLineHeightInTable;
    this.balanceSpaceWidth = init.balanceSpaceWidth;
    this.characterSpacingControl = init.characterSpacingControl;
    this.defaultTabStopTwip = init.defaultTabStopTwip;
    this.decimalSymbol = init.decimalSymbol;
  }

  resetA4(): void {
    this.pages = [];
    this.bandExtent = undefined;
    this.assign({
      width: Math.round(8.27 * 96),
      height: Math.round(11.69 * 96),
      leftMargin: 96,
      rightMargin: 96,
      headerHeight: 96,
      footerHeight: 96,
      headerFromEdge: 0,
      footerFromEdge: 0,
      headerExtent: 0,
      footerExtent: 0,
      pageGap: this.pageGap,
      linePitchPx: undefined,
      adjustLineHeightInTable: undefined,
    });
  }

  assign(init: PageSetupInit): void {
    if (init.width != null) {
      this.width = init.width;
    }
    if (init.height != null) {
      this.height = init.height;
    }
    if (init.leftMargin != null) {
      this.leftMargin = init.leftMargin;
    }
    if (init.rightMargin != null) {
      this.rightMargin = init.rightMargin;
    }
    if (init.headerHeight != null) {
      this.headerHeight = init.headerHeight;
    }
    if (init.footerHeight != null) {
      this.footerHeight = init.footerHeight;
    }
    if (init.headerFromEdge != null) {
      this.headerFromEdge = init.headerFromEdge;
    }
    if (init.footerFromEdge != null) {
      this.footerFromEdge = init.footerFromEdge;
    }
    if (init.headerExtent != null) {
      this.headerExtent = init.headerExtent;
    }
    if (init.footerExtent != null) {
      this.footerExtent = init.footerExtent;
    }
    if (init.pageGap != null) {
      this.pageGap = init.pageGap;
    }
    this.linePitchPx = init.linePitchPx;
    this.adjustLineHeightInTable = init.adjustLineHeightInTable;
    this.balanceSpaceWidth = init.balanceSpaceWidth;
    this.characterSpacingControl = init.characterSpacingControl;
    this.defaultTabStopTwip = init.defaultTabStopTwip;
    this.decimalSymbol = init.decimalSymbol;
  }

  static a4(): PageSetup {
    return new PageSetup();
  }

  get contentWidth(): number {
    return this.width - this.leftMargin - this.rightMargin;
  }

  get contentHeight(): number {
    return Math.max(0, this.contentBottom() - this.contentTop());
  }

  contentLeft(): number {
    return this.leftMargin;
  }

  contentTop(): number {
    const top = this.headerHeight;
    if (top < 0) {
      return Math.abs(top);
    }
    return this.headerExtent > 0 ? Math.max(top, this.headerFromEdge + this.headerExtent) : top;
  }

  contentRight(): number {
    return this.width - this.rightMargin;
  }

  contentBottom(): number {
    const bottom = this.footerHeight;
    if (bottom < 0) {
      return this.height - Math.abs(bottom);
    }
    if (!this.footerExtent) return this.height - bottom;
    return Math.min(this.height - bottom, this.height - this.footerFromEdge - this.footerExtent);
  }

  headerTop(): number {
    return this.headerFromEdge;
  }

  footerTop(): number {
    return this.height - this.footerFromEdge - this.footerExtent;
  }

  bandTop(slot: "header" | "footer"): number {
    return slot === "header" ? this.headerTop() : this.footerTop();
  }

  forSection(section: Section, gutterAtTop: boolean): PageSetup {
    const gutter = section.gutterPx ?? 0;
    const horizontal = gutterAtTop ? 0 : gutter;
    const top = section.topMarginPx ?? 96;
    return new PageSetup({
      width: section.pageWidthPx, height: section.pageHeightPx,
      leftMargin: (section.leftMarginPx ?? 96) + (section.rtlGutter ? 0 : horizontal),
      rightMargin: (section.rightMarginPx ?? 96) + (section.rtlGutter ? horizontal : 0),
      headerHeight: gutterAtTop ? top + (top < 0 ? -gutter : gutter) : top,
      footerHeight: section.bottomMarginPx,
      headerFromEdge: section.headerFromEdgePx ?? 48,
      footerFromEdge: section.footerFromEdgePx ?? 48,
      linePitchPx: sectionGridPitch(section),
      pageGap: this.pageGap,
      adjustLineHeightInTable: this.adjustLineHeightInTable,
      balanceSpaceWidth: this.balanceSpaceWidth,
      characterSpacingControl: this.characterSpacingControl,
      defaultTabStopTwip: this.defaultTabStopTwip,
      decimalSymbol: this.decimalSymbol,
    });
  }

  at(index: number): PageSetup {
    return this.pages[index]?.setup ?? this;
  }

  storyStart(index: number): number {
    return this.pages[index]?.storyTop ?? index * this.contentHeight;
  }

  paperStart(index: number): number {
    return this.pages[index]?.paperTop ?? index * (this.height + this.pageGap);
  }

  addPage(setup: PageSetup, blank = false): void {
    const prev = this.pages.at(-1);
    const storyTop = prev ? prev.storyTop + Math.max(1, prev.setup.contentHeight) : 0;
    const paperTop = prev ? prev.paperTop + prev.setup.height + this.pageGap : 0;
    this.pages.push({ setup, storyTop, paperTop, blank });
  }

  get tallest(): number {
    return this.pages.reduce((max, p) => Math.max(max, p.setup.height), this.height);
  }

  get widest(): number {
    return this.pages.reduce((max, p) => Math.max(max, p.setup.width), this.width);
  }

  pageAtY(y: number, count: number): number {
    let lo = 0, hi = count;
    while (lo + 1 < hi) {
      const mid = (lo + hi) >>> 1;
      if (this.paperStart(mid) <= y) lo = mid;
      else hi = mid;
    }
    return lo;
  }

  stackHeight(pageCount: number): number {
    const last = Math.max(0, pageCount - 1);
    return this.paperStart(last) + this.at(last).height;
  }
}
