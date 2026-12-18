import { describe, expect, it } from "vitest";
import { Block } from "../../src/model/block/Block";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Document } from "../../src/model/document/Document";
import { Line } from "../../src/model/line/Line";
import { Word } from "../../src/model/inline/Word";
import { LinkedNode } from "../../src/model/list/LinkedList";
import { Table, TableCell, TableColumn, TableRow } from "../../src/model/table/Table";
import { WordStreamBuilder } from "../../src/model/flatten/WordStreamBuilder";
import { FallbackMeasurer } from "../../src/layout/measure/FallbackMeasurer";
import { Paginator } from "../../src/layout/page/Paginator";
import { paginateTableRows } from "../../src/layout/page/TablePagination";
import { StoryLayout } from "../../src/layout/StoryLayout";
import { TableLayouter } from "../../src/layout/table/TableLayouter";
import { cellContentOrigin, cellDocumentHeight, cellInsets, DEFAULT_CELL_INSETS, resolveColumnWidths, tableOffset } from "../../src/layout/table/TableMetrics";
import { PlacedAnchor } from "../../src/model/inline/PlacedAnchor";
import { Drawing } from "../../src/model/inline/Drawing";

describe("表格宽度和对齐", () => {
  it("百分比表宽把网格列放大到版心", () => {
    const table = grid([100, 100]);
    table.width = { type: "pct", value: 100 };
    expect(resolveColumnWidths(table, 400)).toEqual([200, 200]);
  });

  it("固定表宽按比例收拢列", () => {
    const table = grid([200, 200]);
    table.width = { type: "dxa", value: 300 };
    expect(resolveColumnWidths(table, 600)).toEqual([150, 150]);
  });

  it("居中和靠右按表宽留出左边空白", () => {
    const table = grid([100, 100]);
    table.columnWidths = [100, 100];
    table.align = "center";
    expect(tableOffset(table, 400)).toBe(100);
    table.align = "right";
    expect(tableOffset(table, 400)).toBe(200);
    table.align = "left";
    table.indent = { type: "dxa", value: 24 };
    expect(tableOffset(table, 400)).toBe(24);
  });

  it("固定居中表保留跨进页边距的网格宽度，并以纸边为上限", () => {
    const table = grid([200, 300]);
    table.align = "center";
    table.layout = "fixed";

    table.columnWidths = resolveColumnWidths(table, 200, 50);
    expect(table.columnWidths).toEqual([120, 180]);
    expect(tableOffset(table, 200)).toBe(-50);
    expect(resolveColumnWidths(table, 200)).toEqual([80, 120]);

    table.anchorType = "relative";
    expect(resolveColumnWidths(table, 200, 50)).toEqual([80, 120]);
  });

  it("排版后居中表的行带着左边空白", () => {
    const table = grid([80]);
    table.align = "center";
    const document = new Document();
    const holder = new Paragraph(1);
    holder.isTable = true;
    holder.table = table;
    document.addParagraph(holder);
    new WordStreamBuilder().buildStoryOnly(document);
    const lines = new StoryLayout().layout(document, {
      contentWidth: 200,
      contentHeight: 400,
      measurer: new FallbackMeasurer(),
      paginate: false,
    });
    expect(lines[0].leftBlankWidth).toBe(60);
  });

  it("未指定单元格边距时上下保留默认内距，显式设为 0 时按 0 计算", () => {
    const table = grid([100]);
    const cell = table.rows[0].cells[0];
    expect(cellInsets(table, cell).top).toBe(DEFAULT_CELL_INSETS.top);
    expect(DEFAULT_CELL_INSETS.top).toBeGreaterThan(0);
    expect(DEFAULT_CELL_INSETS.bottom).toBeGreaterThan(0);
    expect(cellContentOrigin(table, { x: 10, y: 20, height: 30, cell }, 16).y).toBe(20 + DEFAULT_CELL_INSETS.top);

    cell.margin = { top: 0, right: 0, bottom: 0, left: 0 };
    expect(cellContentOrigin(table, { x: 10, y: 20, height: 30, cell }, 16).y).toBe(20);
  });
});

describe("表格行高", () => {
  it("自动与最小行高计入共享边框，固定行高不增加", () => {
    const table = grid([100]);
    const border = { type: "single", size: "12" };
    table.borders = { top: border, insideH: border, bottom: border };
    table.cellMargin = { left: 0, right: 0, top: 0, bottom: 0 };
    table.rows.push(grid([100]).rows[0], grid([100]).rows[0]);
    table.rows.forEach((row, i) => {
      row.cells[0].rowIndex = i;
      row.cells[0].document.paragraphs.head!.data.attrs = { lineRule: "exact", line: "240" };
    });
    Object.assign(table.rows[1], { heightRule: "atLeast", height: 20 });
    Object.assign(table.rows[2], { heightRule: "exact", height: 20 });
    layoutRows(table);
    expect(table.rowHeights).toEqual([18, 22, 20]);
    expect(cellInsets(table, table.rows[1].cells[0]).top).toBe(1);
  });

  it("纵向合并先扣除后续行的实际高度，固定行保持不变", () => {
    const table = grid([80, 80]);
    table.cellMargin = { left: 0, right: 0, top: 0, bottom: 0 };
    const merged = table.rows[0].cells[0];
    merged.rowSpan = 2;
    merged.document.paragraphs.head!.data.attrs = { lineRule: "exact", line: "900" };
    table.rows[0].cells[1].document.paragraphs.head!.data.attrs = { lineRule: "exact", line: "240" };
    const last = grid([80]).rows[0];
    Object.assign(last.cells[0], { rowIndex: 1, colIndex: 1 });
    Object.assign(last, { heightRule: "exact", height: 40 });
    table.rows.push(last);
    layoutRows(table);
    expect(table.rowHeights).toEqual([20, 40]);
    last.heightRule = "atLeast";
    layoutRows(table);
    expect(table.rowHeights).toEqual([16, 44]);
  });

  it("只有纵向合并格时不额外增加空行高度", () => {
    const table = grid([80]);
    table.cellMargin = { left: 0, right: 0, top: 0, bottom: 0 };
    const cell = table.rows[0].cells[0];
    cell.rowSpan = 2;
    cell.document.paragraphs.head!.data.attrs = { lineRule: "exact", line: "900" };
    table.rows.push(new TableRow());
    layoutRows(table);
    expect(table.rowHeights).toEqual([30, 30]);
  });

  function layoutRows(table: Table): void {
    const settings = { contentWidth: 200, contentHeight: 400, measurer: new FallbackMeasurer() };
    const layout = new StoryLayout();
    new TableLayouter((doc, width) => layout.layout(doc, { ...settings, contentWidth: width, paginate: false }))
      .layout(table, settings);
  }

  it("固定行高不被内容撑开，最小值会抬高空行", () => {
    const exact = grid([100]);
    exact.rows[0].heightRule = "exact";
    exact.rows[0].height = 48;
    const atLeast = grid([100]);
    atLeast.rows[0].heightRule = "atLeast";
    atLeast.rows[0].height = 80;
    const layouter = new TableLayouter(() => {
      const line = new Line();
      line.height = 30;
      return [line];
    });
    layouter.layout(exact, { contentWidth: 200, contentHeight: 400, measurer: new FallbackMeasurer() });
    layouter.layout(atLeast, { contentWidth: 200, contentHeight: 400, measurer: new FallbackMeasurer() });
    expect(exact.rowHeights[0]).toBe(48);
    expect(atLeast.rowHeights[0]).toBe(80);
  });
});

describe("表格标题行跨页", () => {
  it("禁止断行的超高行从新页开始，确实放不下才续排", () => {
    const table = grid([100]);
    table.rows[0].keepOnPage = true;
    table.rowHeights = [160];
    expect(paginateTableRows(table, 75, 100).slices).toMatchObject([
      { top: 100, height: 100, clipTop: 0 },
      { top: 200, height: 60, clipTop: 100 },
    ]);
  });

  it("重复标题与超高首行共用一个切片，续页不重复正文", () => {
    const table = grid([100]);
    table.rows[0].header = true;
    table.rows.push(Object.assign(new TableRow(), { keepOnPage: true }));
    table.rowHeights = [20, 170];
    expect(paginateTableRows(table, 50, 100).slices).toMatchObject([
      { top: 100, height: 100, from: 0, to: 2, headerRows: 0 },
      { top: 200, height: 100, from: 1, to: 2, headerRows: 1, clipTop: 80 },
      { top: 300, height: 30, from: 1, to: 2, headerRows: 1, clipTop: 160 },
    ]);
  });

  it("纵向合并跨越标题和正文时跳过重复，保留原始标志", () => {
    const table = grid([100]);
    table.rows[0].header = true;
    table.rows[0].cells[0].rowSpan = 2;
    table.rows.push(new TableRow(), new TableRow());
    table.rowHeights = [30, 60, 60];
    expect(paginateTableRows(table, 0, 100).slices).toMatchObject([
      { top: 0, height: 90 }, { top: 100, height: 60, headerRows: 0 },
    ]);
    expect(table.rows[0].header).toBe(true);
  });

  it("页底至少容纳一行正文才保留表头", () => {
    const table = grid([100]);
    const header = new TableRow();
    header.header = true;
    table.rows.unshift(header);
    table.rowHeights = [20, 80];
    const cell = table.rows[1].cells[0];
    cell.rowIndex = 1;
    cell.margin = { top: 0, bottom: 0 };
    cell.document.paragraphs.head!.data.lines = [0, 20, 40, 60].map(top =>
      Object.assign(new Line(), { top, height: 20, maxCharHeight: 20 }));
    expect(paginateTableRows(table, 65, 100).slices).toMatchObject([
      { top: 100, height: 100, headerRows: 0 },
    ]);
    expect(paginateTableRows(table, 55, 100).slices).toMatchObject([
      { top: 55, height: 40, headerRows: 0 },
      { top: 100, height: 80, headerRows: 1 },
    ]);
  });

  it("下一页切片在正文行前重复标题行", () => {
    const table = new Table();
    table.rowHeights = [30, 40, 40, 40];
    table.rows = table.rowHeights.map((_, index) => {
      const row = new TableRow();
      row.header = index === 0;
      return row;
    });
    const word = new Word();
    word.kind = "table";
    word.table = table;
    const line = new Line();
    line.type = "table";
    line.startNode = new LinkedNode(word);
    line.height = 150;
    const placed = new Paginator().paginate([line], 100);
    expect(placed.map((item) => [item.tableRowFrom, item.tableRowTo, item.tableHeaderRows, item.height, item.top, item.tableClipTop])).toEqual([
      [0, 2, 0, 70, 0, 0],
      [2, 3, 1, 70, 100, 0],
      [3, 4, 1, 70, 200, 0],
    ]);
  });

  it("一行高过一页时只占版心，余下的接到下一页", () => {
    const word = new Word();
    word.kind = "table";
    word.table = new Table();
    word.table.rowHeights = [250];
    word.table.rows = [new TableRow()];
    const line = new Line();
    line.type = "table";
    line.startNode = new LinkedNode(word);
    line.height = 250;
    const placed = new Paginator().paginate([line], 100);
    expect(placed.map((item) => [item.tableRowFrom, item.tableRowTo, item.tableClipTop, item.height, item.top])).toEqual([
      [0, 1, 0, 100, 0],
      [0, 1, 100, 100, 100],
      [0, 1, 200, 50, 200],
    ]);
    for (const item of placed) {
      expect(item.top % 100 + item.height).toBeLessThanOrEqual(100);
    }
  });

  it("页中放不下的超高行先用掉本页剩余版心", () => {
    const lead = new Line();
    lead.height = 40;
    lead.fullHeight = 40;
    const word = new Word();
    word.kind = "table";
    word.table = new Table();
    word.table.rowHeights = [250];
    word.table.rows = [new TableRow()];
    const line = new Line();
    line.type = "table";
    line.startNode = new LinkedNode(word);
    line.height = 250;
    const placed = new Paginator().paginate([lead, line], 100);
    expect(placed.slice(1).map((item) => [item.tableClipTop, item.height, item.top])).toEqual([
      [0, 60, 40],
      [60, 100, 100],
      [160, 90, 200],
    ]);
  });

  it("跨页断点避开穿过网格行边界的合并单元格文字", () => {
    const table = grid([100]);
    table.rowHeights = [50, 50, 50];
    table.rows.push(new TableRow(), new TableRow());
    const cell = table.rows[0].cells[0];
    cell.rowSpan = 3;
    const line = new Line();
    line.top = 87;
    line.height = 20;
    line.maxCharHeight = 20;
    cell.document.paragraphs.head!.data.lines = [line];
    const { slices, y } = paginateTableRows(table, 0, 100);
    expect(slices).toMatchObject([
      { from: 0, to: 2, clipTop: 0, height: 91, top: 0 },
      { from: 1, to: 3, clipTop: 41, height: 59, top: 100 },
    ]);
    expect(y).toBe(159);
    table.rows[1].keepOnPage = true;
    expect(paginateTableRows(table, 0, 100).slices).toMatchObject([
      { from: 0, to: 1, clipTop: 0, height: 50, top: 0 },
      { from: 1, to: 3, clipTop: 0, height: 100, top: 100 },
    ]);
  });

  it("超高行的续页底边收在可见内容，排完后保留完整行高", () => {
    const table = grid([100]);
    table.rowHeights = [270, 60];
    table.rows[0].keepOnPage = true;
    const next = new TableRow();
    next.keepOnPage = true;
    table.rows.push(next);
    const cell = table.rows[0].cells[0];
    cell.margin = { top: 0, bottom: 0, left: 0, right: 0 };
    cell.document.paragraphs.head!.data.lines = [12, 60, 112, 150, 212, 235].map(top => {
      const line = new Line();
      line.top = top;
      line.height = 20;
      line.maxCharHeight = 20;
      return line;
    });

    const { slices } = paginateTableRows(table, 0, 100);
    expect(slices.map(({ from, to, clipTop, height, top }) => [from, to, clipTop, height, top])).toEqual([
      [0, 1, 0, 80, 0],
      [0, 1, 100, 70, 100],
      [0, 1, 200, 70, 200],
      [1, 2, 0, 60, 300],
    ]);

    const picture = new PlacedAnchor(new Drawing(), cell.document.paragraphs.head!.data);
    picture.y = 88;
    picture.height = 8;
    cell.document.anchors = [picture];
    expect(paginateTableRows(table, 0, 100).slices[0].height).toBe(96);
  });

  it("下一行的文字都排不下时页尾停在上一整行", () => {
    const table = grid([100]);
    table.rowHeights = [80, 210];
    const tall = grid([100]).rows[0];
    const cell = tall.cells[0];
    cell.rowIndex = 1;
    cell.margin = { top: 0, bottom: 0, left: 0, right: 0 };
    cell.document.paragraphs.head!.data.lines = [36, 84, 132, 180].map(top => {
      const line = new Line();
      line.top = top;
      line.height = 20;
      line.maxCharHeight = 20;
      return line;
    });
    table.rows.push(tall);

    const { slices } = paginateTableRows(table, 0, 100);
    expect(slices.slice(0, 2).map(({ from, to, clipTop, height, top }) => [from, to, clipTop, height, top])).toEqual([
      [0, 1, 0, 80, 0],
      [1, 2, 0, 56, 100],
    ]);
  });

  it("格子高度把浮动图算进去", () => {
    const document = new Document();
    const paragraph = new Paragraph(1);
    paragraph.addBlock(new Block());
    document.addParagraph(paragraph);
    const line = new Line();
    line.height = 16;
    paragraph.lines = [line];
    const drawing = new Drawing();
    drawing.width = 40;
    drawing.height = 80;
    const placed = new PlacedAnchor(drawing, paragraph);
    placed.y = 4;
    placed.height = 80;
    document.anchors = [placed];
    expect(cellDocumentHeight(document)).toBe(84);
  });
});

function grid(widths: number[]): Table {
  const table = new Table();
  table.columns = widths.map((width) => {
    const column = new TableColumn();
    column.width = width;
    return column;
  });
  const row = new TableRow();
  widths.forEach((_, index) => {
    const cell = new TableCell(new Document());
    cell.rowIndex = 0;
    cell.colIndex = index;
    const paragraph = new Paragraph(1);
    paragraph.addBlock(new Block());
    cell.document.addParagraph(paragraph);
    row.cells.push(cell);
  });
  table.rows = [row];
  return table;
}
