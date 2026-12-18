import { pxToTwip, twipToPx } from "../../shared/units";
import { Line } from "../../model/line/Line";
import { flagOn } from "../../model/style/ParagraphAttrs";
import type { PageFlow } from "./PageFlow";
import { Paginator } from "./Paginator";
import type { Section } from "../../model/document/Section";

export const defaultColumnGap = 48;

export function columnCount(cols: Section["columns"]): number {
  return cols?.count ?? (cols?.items.length || 1);
}

/** Keep gutters fixed, distribute the usable width in proportion to the saved columns. */
export function columnGeometry(cols: Section["columns"], available: number) {
  const count = columnCount(cols);
  if (!cols || !Number.isInteger(count) || count < 2 || count > 44 || !Number.isFinite(available)) return;
  const custom = cols.equalWidth === false;
  const gaps = Array.from({ length: count - 1 }, (_, i) =>
    (custom ? cols.items[i]?.spacingPx : undefined) ?? cols.spacingPx ?? defaultColumnGap);
  if (gaps.some(gap => !Number.isFinite(gap) || gap < 0)) return;
  const usable = available - gaps.reduce((sum, gap) => sum + gap, 0);
  const weights = Array.from({ length: count }, (_, i) => custom ? cols.items[i]?.widthPx ?? 0 : 1);
  if (weights.some(w => !Number.isFinite(w) || w <= 0)) return;
  const total = weights.reduce((sum, w) => sum + w, 0);
  const widths = weights.map(w => usable * w / total);
  if (widths.some(w => !Number.isFinite(w) || w < (custom ? 24 : 1))) return;
  const offsets = [0];
  for (const [i, gap] of gaps.entries()) offsets.push(offsets[i] + widths[i] + gap);
  return { count, widths, gaps, offsets };
}

/** Balance only ordinary text on the final sheet. Keep explicit breaks and positioned objects intact. */
export function balanceLastPage(lines: Line[], pages: PageFlow): void {
  if (pages.columns < 2 || !lines.length) return;
  const last = pages.index(lines[lines.length - 1].top);
  const first = last - last % pages.columns;
  const start = pages.start(first);
  let from = lines.length;
  while (from && lines[from - 1].top >= start - 1e-7) from--;
  const tail = lines.slice(from);
  if (tail.length < 2 || tail.some(line => line.type || line.sharesBand || line.pageIndex != null ||
    flagOn(line.paragraph?.attrs.pageBreakBefore) || line.height <= 0)) return;

  // Reuse normal paragraph pagination so widow/orphan and keep-with-next rules
  // participate in the choice of a column height. Probe copies, never live lines.
  const paginator = new Paginator();
  let lo = 1, hi = pxToTwip(pages.start(first + 1) - start);
  let best: Line[] | undefined;
  while (lo <= hi) {
    const mid = Math.floor((lo + hi) / 2);
    const height = twipToPx(mid);
    const trial = paginator.paginate(tail.map(line => Object.assign(new Line(), line)), height);
    if (trial.some(line => line.height > height + 1e-7 || line.top + line.height > pages.columns * height + 1e-7)) {
      lo = mid + 1;
    } else {
      best = trial;
      hi = mid - 1;
    }
  }
  if (!best) return;
  const height = twipToPx(lo);
  for (const [i, line] of best.entries()) {
    const col = Math.floor((line.top + 1e-7) / height);
    const target = tail[i];
    target.top = pages.start(first + col) + line.top - col * height;
    target.height = line.height;
    target.fullHeight = line.fullHeight;
    target.beforeHeight = line.beforeHeight;
  }
}
