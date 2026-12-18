import { describe, expect, it } from "vitest";
import { readSprms } from "../../src/io/doc/BinaryWord";
import { DocReader } from "../../src/io/doc/DocReader";
import { readRowFormat } from "../../src/io/doc/DocTableFormat";
import { DocWriter } from "../../src/io/doc/DocWriter";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { paginateTableRows } from "../../src/layout/page/TablePagination";
import { cellInsets } from "../../src/layout/table/TableMetrics";
import { Block } from "../../src/model/block/Block";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Document } from "../../src/model/document/Document";
import { Table, TableCell, TableColumn, TableRow, type TableBorders } from "../../src/model/table/Table";

function grid(rows: number, columns: number) {
  const table = new Table();
  for (let c = 0; c < columns; c++) table.columns.push(Object.assign(new TableColumn(), { width: 30 }));
  for (let r = 0; r < rows; r++) {
    const row = new TableRow();
    table.rows.push(row);
    for (let c = 0; c < columns; c++) {
      const cell = new TableCell(new Document());
      cell.colIndex = c;
      cell.rowIndex = r;
      const p = new Paragraph(1);
      p.addBlock(Object.assign(new Block(), { text: r + "-" + c }));
      cell.document.addParagraph(p);
      row.cells.push(cell);
    }
  }
  return table;
}

async function reopen(table: Table) {
  const doc = new Document();
  doc.addParagraph(Object.assign(new Paragraph(1), { table, isTable: true }));
  const result = await new DocReader().read(new DocWriter().write(doc));
  expect(result.warnings).toEqual([]);
  return result.document;
}

describe("Binary DOC table formatting", () => {
  it.each(["center", "right", undefined])("浮动表格定位、自动适应及四边间距保存重开 %s", async leftAlign => {
    const table = grid(4, 2);
    table.layout = "autofit";
    table.anchorType = "relative";
    table.anchorSet = {
      leftFrom: "margin", topFrom: "text", leftAlign, left: leftAlign ? undefined : 20,
      top: 0, distLeft: 12, distTop: 4, distRight: 8, distBottom: 5, allowOverlap: false,
    };
    const host = (await reopen(table)).paragraphs.head!.data;
    expect(host.hasAnchor).toBe(true);
    expect(host.table?.layout).toBe("autofit");
    expect(host.table?.anchorSet).toMatchObject(table.anchorSet);
  });

  it("keeps arbitrary RGB borders, diagonals, shading and per-side margin precedence", async () => {
    const table = grid(3, 3);
    table.cellMargin = { top: 3, left: 4, right: 6, bottom: 5 };
    table.rows[0].cellMargin = { top: 10, bottom: 8 };
    const cell = table.rows[0].cells[1];
    cell.fill = "#cdef81";
    cell.margin = { left: 11, top: 0 };
    cell.hideMark = true;
    table.borders = { insideH: { type: "double", size: "16", color: "#385ca1" } };
    cell.borders = {
      top: { type: "dashed", size: "12", color: "#ac1266" },
      tl2br: { type: "single", size: "4", color: "#672830" },
      tr2bl: { type: "dotted", size: "6", color: "#30df09" },
    };
    const doc = await reopen(table);
    const read = doc.paragraphs.head!.data.table!;
    expect(read.cellMargin).toEqual(table.cellMargin);
    expect(read.rows[0].cellMargin).toEqual(table.rows[0].cellMargin);
    expect(read.borders?.insideH).toEqual(table.borders.insideH);
    const result = read.rows[0].cells[1];
    expect(cellInsets(read, result)).toEqual({ top: 0, left: 11, bottom: 8, right: 6 });
    expect(result.margin).toEqual(cell.margin);
    expect(result.document.hideEndCellMark).toBe(true);
    expect(result.fill).toBe(cell.fill);
    expect(result.borders).toMatchObject({ ...cell.borders, bottom: table.borders.insideH });
    expect(result.borders?.left?.type).toBe("nil");
    expect(read.borders?.top?.type).toBe("nil");
    const modern = await new DocxReader().read(await new DocxWriter().write(doc));
    const back = modern.paragraphs.head!.data.table!;
    expect(back.rows[0].cells[1].fill?.toLowerCase()).toBe(cell.fill);
    expect(cellInsets(back, back.rows[0].cells[1])).toEqual(cellInsets(read, result));
  });

  it("keeps shading at the 22/23, 44/45 and 63 cell boundaries in a large row", async () => {
    const table = grid(1, 63);
    const cells = table.rows[0].cells;
    for (const i of [0, 21, 22, 43, 44, 62]) {
      cells[i].fill = "#ab12" + i.toString(16).padStart(2, "0");
      cells[i].margin = { bottom: i };
    }
    const doc = await reopen(table);
    const result = doc.paragraphs.head!.data.table!.rows[0].cells;
    expect(result.map(c => c.fill)).toEqual(cells.map(c => c.fill));
    expect(result.map(c => c.margin)).toEqual(cells.map(c => c.margin));
  });

  it("keeps merged cells aligned with following cell overrides", async () => {
    const table = grid(2, 3);
    const merged = table.rows[0].cells[0];
    merged.rowSpan = 2;
    merged.fill = "#ffcc22";
    merged.borders = { bottom: { type: "single", size: "8", color: "#ffeedd" } };
    table.rows[1].cells.shift();
    table.rows[1].cells[0].margin = { left: 22 };
    table.rows[1].cells[1].fill = "#810081";
    const doc = await reopen(table);
    const rows = doc.paragraphs.head!.data.table!.rows;
    expect(rows[0].cells[0]).toMatchObject({ rowSpan: 2, fill: merged.fill, borders: merged.borders });
    expect(rows[1].cells).toHaveLength(2);
    expect(rows[1].cells[0].margin?.left).toBe(22);
    expect(rows[1].cells[1].fill).toBe("#810081");
  });

  it("decodes external legacy shading, raw RGB and clipped ranges without reading past the row", () => {
    const borders: TableBorders[] = [];
    const properties = readSprms(Uint8Array.of(
      0x09, 0xd6, 4, 0xc0, 0, 0, 0,
      0x70, 0xd6, 10, 1, 2, 3, 0, 10, 11, 12, 0, 1, 0,
      0x32, 0xd6, 6, 1, 255, 10, 3, 150, 0,
      0x2f, 0xd6, 11, 0, 1, 9, 0x17, 0x28, 0x39, 0, 8, 3, 0, 0,
      0x32, 0xd6, 3, 0, 1, 15,
    ));
    const result = readRowFormat(properties, 2, borders);
    expect(result.fills[0]).toBe("#010203");
    expect(readRowFormat(properties.slice(0, 1), 2, []).fills[0]).toBe("#ff0000");
    expect(result.margins[0]).toBeUndefined();
    expect(result.margins[1]).toEqual({ left: 10, right: 10 });
    expect(result.margins.length).toBe(2);
    expect(borders[0].top).toEqual({ type: "double", size: "8", color: "#172839" });
    expect(borders[0].right).toEqual(borders[0].top);
  });

  it("keeps legacy-only row break flags distinct from modern ones across edits", async () => {
    const table = grid(3, 1);
    table.rows[0].keepOnPage = table.rows[1].keepOnPage = true;
    table.rows[0].legacyKeepOnPageOnly = true;
    const first = (await reopen(table)).paragraphs.head!.data.table!;
    expect(first.rows.map(row => [row.keepOnPage, row.legacyKeepOnPageOnly]))
      .toEqual([[true, true], [true, false], [false, false]]);
    first.rows[0].cells[0].document.paragraphs.head!.data.blocks[0].text = "编辑";
    const second = (await reopen(first)).paragraphs.head!.data.table!;
    expect(second.rows.map(row => row.legacyKeepOnPageOnly)).toEqual([true, false, false]);
  });

  it("moves consecutive headers with the first unsplittable row and repeats them on later pages", async () => {
    const table = grid(4, 1);
    for (const [i, row] of table.rows.entries()) {
      row.height = i < 2 ? 15 : 50;
      row.heightRule = "exact";
      row.header = i < 2;
      row.keepOnPage = true;
    }
    const doc = await reopen(table);
    const result = doc.paragraphs.head!.data.table!;
    result.rowHeights = result.rows.map(row => row.height);
    expect(result.rows.every(row => row.keepOnPage)).toBe(true);
    expect(paginateTableRows(result, 60, 100).slices).toMatchObject([
      { from: 0, to: 3, headerRows: 0, top: 100, height: 80 },
      { from: 3, to: 4, headerRows: 2, top: 200, height: 80 },
    ]);
  });
});
