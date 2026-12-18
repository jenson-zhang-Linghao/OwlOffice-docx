import type { Document } from "../model/document/Document";
import { Section } from "../model/document/Section";
import { pxToTwip, twipToPx } from "../shared/units";
import { columnCount, columnGeometry, defaultColumnGap } from "../layout/page/Columns";
import type { EditCommand } from "./EditCommand";

const defaults = {
  pageWidthPx: twipToPx(11906), pageHeightPx: twipToPx(16838),
  topMarginPx: 96, bottomMarginPx: 96, leftMarginPx: 96, rightMarginPx: 96,
  headerFromEdgePx: 48, footerFromEdgePx: 48, gutterPx: 0,
};
export type PageDimensions = typeof defaults;
export type PagePatch = Partial<PageDimensions> & Pick<Section, "orientation" | "columns" | "docGridType" | "linePitchPx" | "gridCharSpace">;
export const dimensionKeys = Object.keys(defaults) as (keyof PageDimensions)[];

export function dimensions(section?: Section): PageDimensions {
  const values = { ...defaults };
  for (const key of dimensionKeys) values[key] = section?.[key] ?? defaults[key];
  return values;
}

export function validPage(d: PageDimensions, topGutter: boolean): boolean {
  const { pageWidthPx: width, pageHeightPx: height, gutterPx: gutter } = d;
  if (!dimensionKeys.every(key => Number.isFinite(d[key]) && pxToTwip(Math.abs(d[key])) <= 31680)) return false;
  const vertical = Math.abs(d.topMarginPx) + Math.abs(d.bottomMarginPx) + (topGutter ? gutter : 0);
  const horizontal = d.leftMarginPx + d.rightMarginPx + (topGutter ? 0 : gutter);
  return Math.min(d.leftMarginPx, d.rightMarginPx, gutter, d.headerFromEdgePx, d.footerFromEdgePx) >= 0 &&
    width - horizontal >= 1 && height - vertical >= 1 &&
    Math.max(d.headerFromEdgePx, d.footerFromEdgePx) < height / 2;
}

export function columnSpace(d: PageDimensions, topGutter: boolean): number {
  return d.pageWidthPx - d.leftMarginPx - d.rightMarginPx - (topGutter ? 0 : d.gutterPx);
}

function sameColumns(a: Section["columns"], b: Section["columns"]): boolean {
  if (columnCount(a) !== columnCount(b)) return false;
  if (a?.equalWidth === false && b?.equalWidth === false) {
    const units = (v?: number) => v == null ? undefined : pxToTwip(v);
    if (a.items.length !== b.items.length || a.items.some((item, i) =>
      units(item.widthPx) !== units(b.items[i].widthPx) || units(item.spacingPx) !== units(b.items[i].spacingPx))) return false;
  }
  return columnCount(a) === 1 || ((a?.equalWidth !== false) === (b?.equalWidth !== false) &&
    !!a?.separator === !!b?.separator && pxToTwip(a?.spacingPx ?? defaultColumnGap) === pxToTwip(b?.spacingPx ?? defaultColumnGap));
}

export function pagePatch(section: Section, changes: PagePatch): PagePatch {
  const patch = { ...changes };
  const base = dimensions(section);
  if (patch.linePitchPx != null) patch.linePitchPx = twipToPx(pxToTwip(patch.linePitchPx));
  if (patch.columns?.spacingPx != null) {
    patch.columns = { ...patch.columns, spacingPx: twipToPx(pxToTwip(patch.columns.spacingPx)) };
  }
  for (const key of dimensionKeys) {
    if (patch[key] != null) patch[key] = twipToPx(pxToTwip(patch[key]));
  }
  if (changes.orientation || patch.pageWidthPx != null || patch.pageHeightPx != null) {
    let width = patch.pageWidthPx ?? base.pageWidthPx;
    let height = patch.pageHeightPx ?? base.pageHeightPx;
    if (changes.orientation && (changes.orientation === "landscape") !== (width > height)) {
      [width, height] = [height, width];
    }
    patch.pageWidthPx = width;
    patch.pageHeightPx = height;
    patch.orientation = width > height ? "landscape" : "portrait";
  }
  return patch;
}

/** Keep section objects and linked band stories intact across undo and redo. */
export class PageLayoutCommand implements EditCommand {
  private readonly edits: { index: number; before: PagePatch; after: PagePatch }[] = [];
  private readonly empty: boolean;
  readonly invalidSection?: number;

  constructor(private doc: Document, index: number | "all", changes: PagePatch, private reflow: () => void) {
    this.empty = !doc.sections.length;
    const sections = this.empty ? [new Section()] : doc.sections;
    for (const [i, section] of sections.entries()) {
      if (index !== "all" && i !== index) continue;
      const after = pagePatch(section, changes);
      const current = dimensions(section);
      const source = "columns" in after ? after.columns : section.columns;
      const space = columnSpace({ ...current, ...after }, doc.gutterAtTop);
      if (source?.equalWidth === false && ("columns" in after || space !== columnSpace(current, doc.gutterAtTop))) {
        const layout = columnGeometry(source, space);
        if (layout) {
          // Quantize gaps independently. Allocate the remaining twips by cumulative
          // width so the last edge lands exactly on the right margin.
          const gaps = layout.gaps.map(pxToTwip);
          const body = pxToTwip(space) - gaps.reduce((sum, gap) => sum + gap, 0);
          let edge = 0;
          const items = layout.widths.map((width, i) => {
            const next = i === layout.count - 1 ? twipToPx(body) : edge + width;
            const widthPx = twipToPx(pxToTwip(next) - pxToTwip(edge));
            edge = next;
            return i < gaps.length ? { widthPx, spacingPx: twipToPx(gaps[i]) } : { widthPx };
          });
          after.columns = { ...source, items };
        }
      }
      if ("columns" in after && sameColumns(section.columns, after.columns)) delete after.columns;
      const grid = (["docGridType", "linePitchPx", "gridCharSpace"] as const).some(k => k in after && after[k] !== section[k]);
      if (!grid && !("columns" in after) && !dimensionKeys.some(key => after[key] != null && pxToTwip(after[key]) !== pxToTwip(current[key]))) continue;
      const merged = { ...current, ...after };
      const cols = "columns" in after ? after.columns : section.columns;
      if ((after.linePitchPx != null && !(after.linePitchPx >= 1 && pxToTwip(after.linePitchPx) <= 31680)) ||
        (after.gridCharSpace != null && (!Number.isInteger(after.gridCharSpace) || Math.abs(after.gridCharSpace) > 2147483647)) ||
        !validPage(merged, doc.gutterAtTop) ||
        (columnCount(cols) > 1 && !columnGeometry(cols, space) &&
          ("columns" in after || space !== columnSpace(current, doc.gutterAtTop) || cols?.equalWidth !== false))) {
        this.invalidSection = i;
        return;
      }
      const before: PagePatch = {};
      for (const key of dimensionKeys) if (key in after) before[key] = section[key];
      if ("docGridType" in after) before.docGridType = section.docGridType;
      if ("linePitchPx" in after) before.linePitchPx = section.linePitchPx;
      if ("gridCharSpace" in after) before.gridCharSpace = section.gridCharSpace;
      if ("columns" in after) before.columns = section.columns;
      if ("orientation" in after) before.orientation = section.orientation;
      this.edits.push({ index: i, before, after });
    }
  }

  get applicable(): boolean {
    return this.invalidSection == null && this.edits.length > 0;
  }

  do(): void {
    if (!this.applicable) return;
    if (this.empty) this.doc.sections.push(Object.assign(new Section(), defaults));
    for (const edit of this.edits) Object.assign(this.doc.sections[edit.index], edit.after);
    this.reflow();
  }

  undo(): void {
    if (!this.applicable) return;
    if (this.empty) this.doc.sections.pop();
    else for (const edit of this.edits) Object.assign(this.doc.sections[edit.index], edit.before);
    this.reflow();
  }
}
