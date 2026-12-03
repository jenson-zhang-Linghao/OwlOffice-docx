import { TableRow } from "../../../../model/table/Table";
import { attr, children, first } from "../../ooxml/XmlQuery";
import type { ParseContext } from "../ParseContext";
import { TableCellParser } from "./TableCellParser";
import { TableMergeParser } from "./TableMergeParser";
import { readInsetOverrides, readLength } from "./TableMetricParser";

export class TableRowParser {
  private cells = new TableCellParser();
  private merges = new TableMergeParser();

  parse(trNode: Element, ctx: ParseContext, rowIndex: number, prevRows: TableRow[], gridColumns: number): TableRow {
    const row = new TableRow();
    row.cellMargin = readInsetOverrides(first(first(trNode, "w:tblPrEx"), "w:tblCellMar"));
    const trPr = first(trNode, "w:trPr");
    const gridCount = (name: string) => {
      const value = Number(attr(first(trPr, name), "w:val"));
      return Number.isInteger(value) && value >= 0 && value <= gridColumns ? value : 0;
    };
    row.gridBefore = gridCount("w:gridBefore");
    row.gridAfter = gridCount("w:gridAfter");
    row.widthBefore = readLength(first(trPr, "w:wBefore"));
    row.widthAfter = readLength(first(trPr, "w:wAfter"));
    const height = first(trPr, "w:trHeight");
    if (height) {
      const rule = attr(height, "w:hRule");
      row.heightRule = rule === "exact" || rule === "atLeast" ? rule : "auto";
      row.height = ctx.units.twipToPx(attr(height, "w:val")) ?? 0;
    }
    const header = first(trPr, "w:tblHeader");
    if (header) {
      const val = attr(header, "w:val");
      row.header = val !== "0" && val !== "false" && val !== "off";
    }
    const cantSplit = first(trPr, "w:cantSplit");
    if (cantSplit) {
      const value = attr(cantSplit, "w:val");
      row.keepOnPage = value !== "0" && value !== "false" && value !== "off";
    }
    let colIndex = row.gridBefore;
    const entries = children(trNode, "w:tc").map((node) => ({ node, merge: this.merges.parse(first(node, "w:tcPr")) }));
    for (let index = 0; index < entries.length;) {
      const { node, merge } = entries[index++];
      let span = merge.colSpan;
      const firstContinuation = index;
      if (merge.horizontal === "restart") {
        while (entries[index]?.merge.horizontal === "continue") span += entries[index++].merge.colSpan;
      }
      if (!merge.continueRow || !this.cells.continueSpan(prevRows, colIndex, span)) {
        const cell = this.cells.parse(node, ctx, rowIndex, colIndex, { ...merge, colSpan: span });
        for (let continuation = firstContinuation; continuation < index; continuation += 1) {
          const entry = entries[continuation];
          const extra = this.cells.parse(entry.node, ctx, rowIndex, colIndex, entry.merge);
          for (const paragraph of extra.document.paragraphs.toArray()) {
            if (paragraph.isTable || paragraph.blocks.some((block) => block.text || block.drawing || block.charType)) {
              cell.document.addParagraph(paragraph);
            }
          }
        }
        row.cells.push(cell);
      }
      colIndex += span;
    }
    return row;
  }
}
