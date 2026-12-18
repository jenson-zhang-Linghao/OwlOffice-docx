import { PageFlow } from "./PageFlow";
import type { Table } from "../../model/table/Table";
import { canRepeatHeader, cellContentOrigin, cellDocumentHeight, cellInsets, cellLineBand, headerRowCount } from "../table/TableMetrics";

export interface TablePageSlice {
  from: number;
  to: number;
  clipTop: number;
  height: number;
  headerRows: number;
  top: number;
}

type Band = { top: number; bottom: number };
const EPS = 0.01;
const CUT_BORDER_SPACE = 1;

/** 优先整行分页。必须切开一行时，退到可见文字之间的最近断点。 */
export function paginateTableRows(table: Table, startY: number, pageHeight: number, firstPage?: number, pages = new PageFlow(Math.max(1, pageHeight))): { slices: TablePageSlice[]; y: number } {
  const heights = table.rowHeights;
  const offsets = rowOffsets(heights);
  // A vertical merge across the header boundary cannot be drawn twice safely.
  const marked = headerRowCount(table);
  const headerCount = canRepeatHeader(table, marked) ? marked : 0;
  const headerHeight = offsets[headerCount] ?? 0;
  const slices: TablePageSlice[] = [];
  const splitTextRows = !table.anchorType;
  const total = offsets.at(-1)!;
  let bands: Band[] | undefined;
  const textBands = () => bands ??= breakBands(table, offsets, total);
  let row = 0;
  let source = 0;
  let y = startY;

  while (row < heights.length && source < total - EPS) {
    const firstPageTop = firstPage === undefined ? undefined : pages.start(firstPage);
    const current = Math.max(y, firstPageTop ?? 0);
    const page = pages.heightAtY(current);
    const room = pages.remaining(current) + current - y;
    if (room <= EPS) {
      y += room;
      continue;
    }
    const atTop = room >= page - EPS;
    // Keep the initial header group with at least one body line. A short
    // remainder at the foot of a page must not become a header-only slice.
    if (!atTop && source === 0 && headerCount > 0 && headerCount < heights.length &&
        headerHeight < page - EPS && offsets[headerCount + 1] > room + EPS &&
        (room <= headerHeight + EPS || !splitTextRows || table.rows[headerCount].keepOnPage ||
          !canSplitBefore(textBands(), headerHeight, room))) {
      y += room;
      continue;
    }
    const header = row >= headerCount && headerHeight > EPS && headerHeight < page - EPS ? headerHeight : 0;
    const prefix = atTop ? header : 0;
    const rowLeft = offsets[row + 1] - source;
    const clipTop = source - offsets[row];
    if (clipTop <= EPS && !atTop && (table.rows[row]?.keepOnPage || rowLeft <= page - header + EPS) && rowLeft > room + EPS
      && (!splitTextRows || table.rows[row]?.keepOnPage || !canSplitBefore(textBands(), source, source + room))) {
      y += room;
      continue;
    }

    const limit = source + room - prefix;
    let next = row;
    while (next < heights.length && offsets[next + 1] <= limit + EPS) {
      next += 1;
    }
    const splitNext = splitTextRows && next < heights.length && !table.rows[next]?.keepOnPage
      && canSplitBefore(textBands(), offsets[next], limit);
    // At the top of a fresh page an oversized first body row has to split.
    // Keep the header and the first slice in one box, even for a nonbreaking row.
    const oversizedFirst = atTop && source === 0 && headerCount > 0 && next === headerCount
      && headerHeight < room - EPS && table.rows[next]?.keepOnPage;
    const ideal = oversizedFirst ? limit
      : splitNext && limit - source > CUT_BORDER_SPACE + EPS ? limit - CUT_BORDER_SPACE
      : next > row ? Math.min(offsets[next], limit) : Math.min(offsets[row + 1], limit);
    if (ideal <= source + EPS) {
      y += room;
      continue;
    }
    let end = ideal;
    if (ideal < total - EPS) {
      const safe = safeBreak(textBands(), ideal);
      if (safe > source + EPS) {
        end = safe;
        let cutRow = Math.max(row, next);
        while (cutRow > row && offsets[cutRow] >= end - EPS) {
          cutRow -= 1;
        }
        if (table.rows[cutRow]?.keepOnPage && offsets[cutRow] >= source - EPS && heights[cutRow] <= page - header + EPS
          && end < offsets[cutRow + 1] - EPS) {
          const beforeRow = safeBreak(textBands(), offsets[cutRow]);
          if (beforeRow > source + EPS) {
            end = beforeRow;
          } else if (!atTop) {
            y += room;
            continue;
          }
        }
      } else if (!atTop) {
        y += room;
        continue;
      }
    }

    const from = row;
    while (row < heights.length && offsets[row + 1] <= end + EPS) {
      row += 1;
    }
    const partial = row < heights.length && end > offsets[row] + EPS;
    const sliceBands = partial && splitTextRows ? textBands() : undefined;
    const complete = sliceBands && lastCompleteBand(sliceBands, end);
    const previous = slices.at(-1);
    const followsBodyRow = previous && from > headerCount && previous.to === from && previous.top >= y + room - page - EPS;
    if (sliceBands && followsBodyRow && !atTop && row === from && clipTop <= EPS && (complete?.bottom ?? 0) <= source + EPS
      && (sliceBands[bandBefore(sliceBands, end) + 1]?.top ?? Infinity) < offsets[row + 1] - EPS) {
      // 这一页放不下一行内容。下一行从续页开始，已排完的行在原处收口。
      y += room;
      continue;
    }
    // 完整行保留行高，跨页行的底边收在本页最后一条可见内容处。
    const visibleEnd = complete && complete.bottom > Math.max(offsets[row], source) + EPS
      ? Math.min(end, complete.bottom) : end;
    const height = prefix + visibleEnd - source;
    slices.push({ from, to: partial ? row + 1 : row, clipTop, height, headerRows: prefix ? headerCount : 0, top: y });
    source = partial ? end : offsets[row];
    y += partial || end < ideal - EPS ? room : height;
  }

  return { slices, y };
}

function rowOffsets(heights: number[]): number[] {
  const offsets = [0];
  for (const height of heights) {
    offsets.push(offsets.at(-1)! + height);
  }
  return offsets;
}

function breakBands(table: Table, offsets: number[], bottom: number): Band[] {
  const bands: Band[] = [];
  collectBands(table, offsets, 0, { top: 0, bottom }, bands);
  bands.sort((a, b) => a.top - b.top);
  const merged: Band[] = [];
  for (const band of bands) {
    const previous = merged.at(-1);
    if (previous && band.top < previous.bottom - EPS) {
      previous.bottom = Math.max(previous.bottom, band.bottom);
    } else {
      merged.push(band);
    }
  }
  return merged;
}

function collectBands(table: Table, offsets: number[], tableTop: number, visible: Band, found: Band[]): void {
  for (const row of table.rows) {
    for (const cell of row.cells) {
      const y = tableTop + offsets[cell.rowIndex];
      const height = offsets[Math.min(table.rows.length, cell.rowIndex + Math.max(1, cell.rowSpan))] - offsets[cell.rowIndex];
      const origin = cellContentOrigin(table, { x: 0, y, height, cell }, cellDocumentHeight(cell.document));
      const cellTop = Math.max(y, visible.top);
      const cellBottom = Math.min(y + height, visible.bottom);
      for (const anchor of cell.document.anchors) {
        if (anchor.drawing.hidden) continue;
        const start = cell.textDirection ? y + cellInsets(table, cell).top + anchor.x : origin.y + anchor.y;
        const top = Math.max(start, cellTop);
        const bottom = Math.min(start + (cell.textDirection ? anchor.width : anchor.height), cellBottom);
        if (bottom > top + EPS) found.push({ top, bottom });
      }
      for (const paragraph of cell.document.paragraphs.toArray()) {
        for (const line of paragraph.lines) {
          if (cell.textDirection) {
            const start = y + cellInsets(table, cell).top;
            let node = line.startNode;
            for (let i = 0; node && i < line.length; i += 1, node = node.next) {
              const word = node.data;
              if (word.isEnterChar()) continue;
              const top = Math.max(start + word.left, cellTop);
              const bottom = Math.min(start + word.left + word.kernedWidth, cellBottom);
              if (bottom > top + EPS) found.push({ top, bottom });
            }
            continue;
          }
          const nested = line.type === "table" ? line.startNode?.data.table : undefined;
          if (nested) {
            collectBands(nested, rowOffsets(nested.rowHeights), origin.y + line.top, { top: cellTop, bottom: cellBottom }, found);
            continue;
          }
          const band = cellLineBand(line);
          const top = Math.max(origin.y + band.top, cellTop);
          const bottom = Math.min(origin.y + band.bottom, cellBottom);
          if (bottom > top + EPS) {
            found.push({ top, bottom });
          }
        }
      }
    }
  }
}

function canSplitBefore(bands: Band[], rowTop: number, limit: number): boolean {
  return limit - CUT_BORDER_SPACE > rowTop + EPS
    && (lastCompleteBand(bands, limit - CUT_BORDER_SPACE)?.bottom ?? 0) > rowTop + EPS;
}

function lastCompleteBand(bands: Band[], limit: number): Band | undefined {
  const index = bandBefore(bands, limit);
  const band = bands[index];
  return band && band.bottom <= limit + EPS ? band : bands[index - 1];
}

function safeBreak(bands: Band[], limit: number): number {
  const band = bands[bandBefore(bands, limit)];
  return band && band.bottom > limit + EPS ? band.top : limit;
}

function bandBefore(bands: Band[], limit: number): number {
  let lower = 0;
  let upper = bands.length;
  while (lower < upper) {
    const middle = (lower + upper) >>> 1;
    if (bands[middle].top < limit - EPS) {
      lower = middle + 1;
    } else {
      upper = middle;
    }
  }
  return lower - 1;
}
