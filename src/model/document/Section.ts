import type { SectionBreak } from "./PageLabel";
import type { Document } from "./Document";
import type { HeaderFooterType } from "./DocumentKind";

export class Section {
  headers = new Map<HeaderFooterType, Document>();
  footers = new Map<HeaderFooterType, Document>();
  inheritedHeaders = new Set<HeaderFooterType>();
  inheritedFooters = new Set<HeaderFooterType>();
  orientation?: "portrait" | "landscape";
  gridCharSpace?: number;
  columns?: {
    count?: number;
    equalWidth?: boolean;
    separator?: boolean;
    spacingPx?: number;
    items: { widthPx?: number; spacingPx?: number }[];
  };
  pageWidthPx?: number;
  pageHeightPx?: number;
  leftMarginPx?: number;
  rightMarginPx?: number;
  topMarginPx?: number;
  bottomMarginPx?: number;
  gutterPx?: number;
  rtlGutter = false;
  headerFromEdgePx?: number;
  footerFromEdgePx?: number;
  titlePg = false;
  breakType: SectionBreak = "nextPage";
  pageNumStart?: number;
  pageNumFmt?: string;
  linePitchPx?: number;
  docGridType?: string;
}
