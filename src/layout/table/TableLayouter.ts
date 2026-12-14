import type { Document } from "../../model/document/Document";
import { Line } from "../../model/line/Line";
import type { Table, TableCell } from "../../model/table/Table";
import { WordStreamBuilder } from "../../model/flatten/WordStreamBuilder";
import { TableBorderResolve } from "../../render/table/TableBorderResolve";
import { MIN_ROW_HEIGHT } from "../LayoutConstants";
import type { LayoutConstraints } from "../LayoutConstraints";
import { cellDocumentHeight, cellInsets, resolveColumnWidths } from "./TableMetrics";

export class TableLayouter {
  constructor(private readonly layoutCell: (document: Document, width: number) => Line[]) {}

  layout(table: Table, constraints: LayoutConstraints): void {
    const left = constraints.leftMargin ?? 0;
    const right = (constraints.pageWidth ?? constraints.contentWidth) - left - constraints.contentWidth;
    const sideMargin = constraints.paginate === false ? 0 : Math.max(0, Math.min(left, right));
    const widths = resolveColumnWidths(table, constraints.contentWidth, sideMargin);
    table.columnWidths = widths;
    const words = new WordStreamBuilder();
    const edges = this.rowEdges(table);
    table.rowBorderWidths = edges;
    const rowHeights = table.rows.map((row, index) => {
      if (row.heightRule === "exact" && row.height > 0) return row.height;
      const minimum = row.heightRule === "atLeast" ? row.height : 0;
      return minimum + (edges[index] + edges[index + 1]) / 2;
    });
    const merged: { cell: TableCell; required: number }[] = [];
    const vertical: TableCell[] = [];

    for (const row of table.rows) {
      for (const cell of row.cells) {
        const width = this.cellWidth(cell, widths);
        const margin = cellInsets(table, cell);
        if (cell.document.words.length === 0) {
          words.buildStoryOnly(cell.document);
        }
        if (cell.textDirection) {
          vertical.push(cell);
          continue;
        }
        this.layoutCell(cell.document, Math.max(20, width - margin.left - margin.right));
        const content = cellDocumentHeight(cell.document);
        const required = content + margin.top + margin.bottom;
        if (cell.rowSpan > 1) {
          merged.push({ cell, required });
        } else if (row.heightRule !== "exact" || !row.height) {
          rowHeights[cell.rowIndex] = Math.max(rowHeights[cell.rowIndex], required);
        }
      }
    }
    // 先确定普通单元格与最小行高，再将合并格的缺口补到最后一个可增长的行。
    for (const { cell, required } of merged) {
      const extra = required - this.sumRange(rowHeights, cell.rowIndex, cell.rowSpan);
      if (extra <= 0) continue;
      const end = Math.min(rowHeights.length, cell.rowIndex + cell.rowSpan);
      const empty: number[] = [];
      for (let j = cell.rowIndex; j < end; j++) {
        if (rowHeights[j] === 0 && table.rows[j].heightRule !== "exact") empty.push(j);
      }
      if (empty.length) {
        for (const index of empty) rowHeights[index] = extra / empty.length;
        continue;
      }
      let i = end - 1;
      while (i >= cell.rowIndex && table.rows[i].heightRule === "exact") i--;
      if (i >= cell.rowIndex) rowHeights[i] += extra;
    }
    for (const cell of vertical) {
      const row = table.rows[cell.rowIndex];
      if (row.heightRule === "exact") continue;
      const margin = cellInsets(table, cell);
      const current = this.sumRange(rowHeights, cell.rowIndex, cell.rowSpan);
      const width = this.cellWidth(cell, widths);
      const available = row.height > 0 ? current : Math.max(current, Math.min(constraints.contentHeight, width * 2));
      const laid = this.layoutCell(cell.document, Math.max(20, available - margin.top - margin.bottom));
      const advance = laid.reduce((max, line) => Math.max(max, line.totalCharWidth + line.leftBlankWidth), 0);
      rowHeights[cell.rowIndex] += Math.max(0, advance + margin.top + margin.bottom - current);
    }
    for (const cell of vertical) {
      const margin = cellInsets(table, cell);
      const height = this.sumRange(rowHeights, cell.rowIndex, cell.rowSpan);
      this.layoutCell(cell.document, Math.max(20, height - margin.top - margin.bottom));
    }
    // 完全没有可测内容和高度约束的空行仍需可编辑。
    table.rowHeights = rowHeights.map(height => height > 0 ? height : MIN_ROW_HEIGHT);
  }

  private rowEdges(table: Table): number[] {
    const borders = new TableBorderResolve();
    const edges = new Array<number>(table.rows.length + 1).fill(0);
    for (const row of table.rows) {
      for (const cell of row.cells) {
        for (const side of ["top", "bottom"] as const) {
          const at = cell.rowIndex + (side === "top" ? 0 : cell.rowSpan);
          const border = cell.borders?.[side] ?? borders.tableEdge(table, cell, side);
          if (at < edges.length) edges[at] = Math.max(edges[at], borders.widthPx(border));
        }
      }
    }
    return edges;
  }

  private cellWidth(cell: TableCell, widths: number[]): number {
    let width = 0;
    for (let i = 0; i < cell.colSpan; i += 1) {
      width += widths[cell.colIndex + i] ?? 0;
    }
    return width;
  }

  private sumRange(heights: number[], start: number, count: number): number {
    let sum = 0;
    for (let i = 0; i < count; i += 1) {
      sum += heights[start + i] ?? 0;
    }
    return sum;
  }
}
