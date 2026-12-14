import type { PageOrigin, PageRange } from "../../editor/StoryEditor";
import type { PageSetup } from "../../render/page/PageSetup";

export const SIDE_PAD = 40;
export const TOP_PAD = 32;

export function pageOriginX(clientWidth: number, pageWidth: number, sidePad = SIDE_PAD): number {
  if (clientWidth >= pageWidth + sidePad * 2) {
    return Math.round((clientWidth - pageWidth) / 2);
  }
  return sidePad;
}

export function pageOrigins(pageSetup: PageSetup, pageCount: number, originX: number): PageOrigin[] {
  const origins: PageOrigin[] = [];
  const widest = pageSetup.widest;
  for (let i = 0; i < pageCount; i += 1) {
    origins.push({
      x: originX + (widest - pageSetup.at(i).width) / 2,
      y: TOP_PAD + pageSetup.paperStart(i),
    });
  }
  return origins;
}

export function visiblePageRange(setup: PageSetup, count: number, top: number, bottom: number): PageRange {
  if (!count) return { start: 0, end: 0 };
  const first = setup.pageAtY(top - TOP_PAD, count);
  const start = first + Number(TOP_PAD + setup.paperStart(first) + setup.at(first).height < top);
  const end = bottom < TOP_PAD ? 0 : setup.pageAtY(bottom - TOP_PAD, count) + 1;
  return { start, end };
}
