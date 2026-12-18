import { twipToPx } from "../../shared/units";
import type { Document } from "../document/Document";

export type TableBorderSide =
  | "top"
  | "left"
  | "bottom"
  | "right"
  | "insideH"
  | "insideV"
  | "tl2br"
  | "tr2bl";

export interface TableBorders {
  top?: TableBorder;
  left?: TableBorder;
  bottom?: TableBorder;
  right?: TableBorder;
  insideH?: TableBorder;
  insideV?: TableBorder;
  tl2br?: TableBorder;
  tr2bl?: TableBorder;
}

export interface TableBorder {
  type?: string;
  size?: string;
  color?: string;
}

/** dxa 的 value 已换成像素；pct 的 value 是百分比，100 表示整行宽。 */
export interface TableLength {
  type: "auto" | "dxa" | "pct";
  value: number;
}

export interface TableInsets {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface TableAnchor {
  leftFrom?: string;
  left?: number;
  leftAlign?: string;
  topFrom?: string;
  top?: number;
  topAlign?: string;
  distLeft?: number;
  distRight?: number;
  distTop?: number;
  distBottom?: number;
  allowOverlap?: boolean;
}

/** 默认单元格内边距：左右 0.08 英寸（108 dxa），上下留 3pt（60 dxa）避免文字贴住边框。 */
export const DEFAULT_CELL_INSETS: TableInsets = {
  top: twipToPx(60),
  right: twipToPx(108),
  bottom: twipToPx(60),
  left: twipToPx(108),
};

/** Word 文件没有另设单元格边距时的默认值。新建表格可独立设置边距。 */
export function wordCellInsets(): TableInsets {
  return { top: 0, right: twipToPx(108), bottom: 0, left: twipToPx(108) };
}

export class TableCell {
  colIndex = 0;
  rowIndex = 0;
  colSpan = 1;
  rowSpan = 1;
  borders?: TableBorders;
  fill?: string;
  /** 单元格首选宽度，盖过同一列的网格宽。 */
  width?: TableLength;
  vAlign?: "top" | "center" | "bottom";
  textDirection?: "tbRl" | "tbRlV";
  hideMark?: boolean;
  /** tcMar 只覆盖显式指定的边距。 */
  margin?: Partial<TableInsets>;

  constructor(public document: Document) {}
}

export class TableRow {
  cells: TableCell[] = [];
  gridBefore = 0;
  gridAfter = 0;
  widthBefore?: TableLength;
  widthAfter?: TableLength;
  /** auto 跟内容；atLeast 不低于 height；exact 固定为 height。 */
  heightRule?: "auto" | "atLeast" | "exact";
  height = 0;
  header = false;
  keepOnPage = false;
  /** Preserve the legacy-only row break setting when rebuilding a binary DOC. */
  legacyKeepOnPageOnly = false;
  /** tblPrEx 中覆盖表级默认值的单元格边距。 */
  cellMargin?: Partial<TableInsets>;
}

export class TableColumn {
  width = 0;
}

export class Table {
  columns: TableColumn[] = [];
  rows: TableRow[] = [];
  columnWidths: number[] = [];
  rowHeights: number[] = [];
  /** 排版后每条水平边界的显式线宽，相邻两行共享。 */
  rowBorderWidths?: number[];
  styleId?: string;
  borders?: TableBorders;
  anchorType?: "relative";
  anchorSet?: TableAnchor;
  /** 缺省按网格宽；居中的固定表可以使用纸张两侧的页边距。 */
  width?: TableLength;
  layout?: "fixed" | "autofit";
  align?: string;
  indent?: TableLength;
  /** 缺省时左右 108 twip、上下 0，和 Word 的单元格边距一致。 */
  cellMargin?: TableInsets;
}
