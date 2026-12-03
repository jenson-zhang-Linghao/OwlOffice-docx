import { attr, first } from "../../ooxml/XmlQuery";

export interface CellMerge {
  colSpan: number;
  rowSpan: number;
  continueRow: boolean;
  horizontal?: "restart" | "continue";
}

export class TableMergeParser {
  parse(tcPr: Element | null): CellMerge {
    const merge: CellMerge = {
      colSpan: 1,
      rowSpan: 1,
      continueRow: false,
    };
    if (!tcPr) {
      return merge;
    }
    const span = Number(attr(first(tcPr, "w:gridSpan"), "w:val"));
    if (Number.isSafeInteger(span) && span > 0) {
      merge.colSpan = span;
    }
    const horizontal = first(tcPr, "w:hMerge");
    if (horizontal) {
      merge.horizontal = attr(horizontal, "w:val") === "restart" ? "restart" : "continue";
    }
    const vMerge = first(tcPr, "w:vMerge");
    if (vMerge) {
      const val = attr(vMerge, "w:val");
      merge.continueRow = val !== "restart";
      if (val === "restart") {
        merge.rowSpan = 1;
      }
    }
    return merge;
  }
}
