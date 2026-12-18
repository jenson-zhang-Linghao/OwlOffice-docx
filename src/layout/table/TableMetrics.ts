import type { Document } from "../../model/document/Document";
import type { Line } from "../../model/line/Line";
import { DEFAULT_CELL_INSETS, type Table, type TableCell, type TableInsets, type TableLength } from "../../model/table/Table";

export { DEFAULT_CELL_INSETS };

export function cellInsets(table: Table | undefined, cell: TableCell): TableInsets {
  const defaults = table?.cellMargin ?? DEFAULT_CELL_INSETS;
  const row = table?.rows[cell.rowIndex]?.cellMargin;
  const inset = row || cell.margin ? { ...defaults, ...row, ...cell.margin } : defaults;
  const edges = table?.rowBorderWidths;
  if (!edges) return inset;
  const top = (edges[cell.rowIndex] ?? 0) / 2;
  const bottom = (edges[cell.rowIndex + cell.rowSpan] ?? 0) / 2;
  return top || bottom ? { ...inset, top: inset.top + top, bottom: inset.bottom + bottom } : inset;
}

export function cellContentHeight(lines: Line[]): number {
  return lines.reduce((sum, line) => sum + (line.sharesBand ? 0 : line.height), 0);
}

export function cellDocumentHeight(document: Document): number {
  const lines = document.paragraphs.toArray().flatMap((paragraph) => paragraph.lines);
  const last = lines.at(-1);
  if (document.hideEndCellMark && last?.length === 1 && last.startNode?.data.isEnterChar()) {
    lines.pop();
  }
  const text = cellContentHeight(lines);
  const float = document.anchors.reduce((max, anchor) => anchor.drawing.hidden ? max : Math.max(max, anchor.y + anchor.height), 0);
  return Math.max(text, float);
}

/** 断页和命中使用同一段可见行内容，段前、段后的留白可以跨页。 */
export function cellLineBand(line: Line): { top: number; bottom: number } {
  if (line.type) {
    return { top: line.top, bottom: line.top + line.height };
  }
  const contentTop = line.top + line.beforeHeight;
  const contentBottom = line.top + line.height - line.afterHeight;
  if (line.paragraph?.attrs.lineRule === "exact") {
    return { top: contentTop, bottom: contentBottom };
  }
  const inkTop = contentTop + line.contentOffsetY;
  return { top: inkTop, bottom: inkTop + Math.max(line.maxCharHeight, 14) };
}

/** 单元格内容区左上角。垂直对齐在上下边距之间挪动。 */
export function cellContentOrigin(
  table: Table | undefined,
  box: { x: number; y: number; height: number; cell: TableCell; visibleY?: number; visibleHeight?: number },
  contentHeight: number,
): { x: number; y: number } {
  const margin = cellInsets(table, box.cell);
  const visibleY = box.visibleY ?? box.y;
  // 跨页普通单元格使用第一片可见高度对齐，后续片段接着原内容绘制。
  const height = table?.anchorType || box.cell.rowSpan > 1 ? box.height
    : visibleY > box.y + 0.01 ? 0 : box.visibleHeight ?? box.height;
  const inner = Math.max(0, height - margin.top - margin.bottom);
  let y = box.y + margin.top;
  if (box.cell.vAlign === "center") {
    y += Math.max(0, (inner - contentHeight) / 2);
  } else if (box.cell.vAlign === "bottom") {
    y += Math.max(0, inner - contentHeight);
  }
  return { x: box.x + margin.left, y };
}

export function cellFlowOrigin(
  table: Table | undefined,
  box: { x: number; y: number; width: number; height: number; cell: TableCell; visibleY?: number; visibleHeight?: number },
  contentHeight: number,
): { x: number; y: number; vertical: boolean } {
  if (!box.cell.textDirection) return { ...cellContentOrigin(table, box, contentHeight), vertical: false };
  const margin = cellInsets(table, box.cell);
  const free = Math.max(0, box.width - margin.left - margin.right - contentHeight);
  const shift = box.cell.vAlign === "bottom" ? free : box.cell.vAlign === "center" ? free / 2 : 0;
  return { x: box.x + box.width - margin.right - shift, y: box.y + margin.top, vertical: true };
}

export function tableOffset(table: Table, contentWidth: number): number {
  const width = table.columnWidths.reduce((sum, column) => sum + column, 0);
  const indent = lengthPx(table.indent, contentWidth);
  if (table.align === "center") {
    const offset = (contentWidth - width) / 2;
    return isCenteredFixed(table) ? offset : Math.max(0, offset);
  }
  if (table.align === "right" || table.align === "end") {
    return Math.max(0, contentWidth - width);
  }
  return Math.max(0, indent);
}

export function canRepeatHeader(table: Table, count: number): boolean {
  return count < table.rows.length && table.rows.slice(0, count)
    .every((row) => row.cells.every((cell) => cell.rowIndex + cell.rowSpan <= count));
}

export function headerRowCount(table: Table): number {
  let count = 0;
  for (const row of table.rows) {
    if (!row.header) {
      break;
    }
    count += 1;
  }
  return count;
}

function isCenteredFixed(table: Table): boolean {
  return table.align === "center" && table.layout === "fixed" && !table.anchorType;
}

export function resolveColumnWidths(table: Table, contentWidth: number, sideMargin = 0): number[] {
  const spanned = table.rows.reduce((max, row) => {
    const end = row.cells.reduce((col, cell) => Math.max(col, cell.colIndex + cell.colSpan), 0);
    return Math.max(max, end);
  }, 0);
  const count = Math.max(table.columns.length, spanned, 1);
  const raw = Array.from({ length: count }, (_, index) => table.columns[index]?.width || 0);
  const target = tableWidthPx(table.width, contentWidth);
  for (const row of table.rows) {
    for (const cell of row.cells) {
      if (cell.colSpan !== 1 || cell.colIndex >= count || !cell.width) {
        continue;
      }
      if (cell.width.type === "dxa") {
        raw[cell.colIndex] = cell.width.value;
      } else if (cell.width.type === "pct") {
        raw[cell.colIndex] = ((target ?? contentWidth) * cell.width.value) / 100;
      }
    }
  }
  const total = raw.reduce((sum, width) => sum + width, 0);
  // 固定列宽的居中表可以伸进页边距。嵌套和浮动表仍按各自容器排版。
  const goal = isCenteredFixed(table)
    ? Math.min(target ?? total, contentWidth + 2 * sideMargin)
    : target ?? Math.min(total, contentWidth);
  if (total <= 0) {
    const each = (goal > 0 ? goal : contentWidth) / count;
    return Array.from({ length: count }, () => each);
  }
  if (goal > 0 && Math.abs(goal - total) >= 1 / 30) {
    const scale = goal / total;
    return raw.map((width) => width * scale);
  }
  return raw;
}

function tableWidthPx(width: TableLength | undefined, contentWidth: number): number | null {
  if (!width || width.type === "auto") {
    return null;
  }
  if (width.type === "pct") {
    return (contentWidth * width.value) / 100;
  }
  return width.value > 0 ? width.value : null;
}

function lengthPx(length: TableLength | undefined, contentWidth: number): number {
  if (!length || length.type === "auto") {
    return 0;
  }
  if (length.type === "pct") {
    return (contentWidth * length.value) / 100;
  }
  return length.value;
}
