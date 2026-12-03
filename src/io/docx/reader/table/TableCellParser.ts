import { flagOn } from "../../../../model/style/ParagraphAttrs";
import { Document } from "../../../../model/document/Document";
import { TableCell } from "../../../../model/table/Table";
import { attr, first } from "../../ooxml/XmlQuery";
import type { ParseContext } from "../ParseContext";
import { TableBordersParser } from "./TableBordersParser";
import { readInsetOverrides, readLength } from "./TableMetricParser";
import type { CellMerge } from "./TableMergeParser";

export class TableCellParser {
  private borders = new TableBordersParser();

  parse(tcNode: Element, ctx: ParseContext, rowIndex: number, colIndex: number, merge: CellMerge): TableCell {
    const tcPr = first(tcNode, "w:tcPr");
    const nested =
      ctx.storyParser?.parseRoot(tcNode, ctx, "cell") ?? new Document();

    nested.fitDocxCellPunctuation = true;
    const cell = new TableCell(nested);
    cell.rowIndex = rowIndex;
    cell.colIndex = colIndex;
    cell.colSpan = merge.colSpan;
    cell.rowSpan = merge.rowSpan;
    cell.borders = this.borders.parse(tcPr, "w:tcBorders");
    const fill = attr(first(tcPr, "w:shd"), "w:fill");
    if (fill && fill !== "auto") {
      cell.fill = fill.startsWith("#") ? fill : `#${fill}`;
    }
    const vAlign = attr(first(tcPr, "w:vAlign"), "w:val");
    if (vAlign === "top" || vAlign === "center" || vAlign === "bottom") {
      cell.vAlign = vAlign;
    }
    const direction = attr(first(tcPr, "w:textDirection"), "w:val");
    if (direction === "tbRl" || direction === "tbRlV") cell.textDirection = direction;
    const hide = first(tcPr, "w:hideMark");
    if (hide) {
      cell.hideMark = flagOn(attr(hide, "w:val") ?? "1");
      nested.hideEndCellMark = cell.hideMark;
    }
    cell.margin = readInsetOverrides(first(tcPr, "w:tcMar"));
    cell.width = readLength(first(tcPr, "w:tcW"));
    return cell;
  }

  continueSpan(prevRows: { cells: TableCell[] }[], colIndex: number, colSpan: number): boolean {
    for (let i = prevRows.length - 1; i >= 0; i -= 1) {
      const origin = prevRows[i].cells.find((cell) =>
        cell.colIndex < colIndex + colSpan && cell.colIndex + cell.colSpan > colIndex &&
        cell.rowIndex + cell.rowSpan >= prevRows.length,
      );
      if (origin) {
        if (origin.colIndex !== colIndex || origin.colSpan !== colSpan) return false;
        origin.rowSpan += 1;
        return true;
      }
    }
    return false;
  }
}
