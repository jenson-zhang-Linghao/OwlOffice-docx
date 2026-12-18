import { Selection } from "../../src/selection/Selection";
import { SelectionPainter } from "../../src/selection/SelectionPainter";
import { SelRange } from "../../src/selection/SelRange";
import type { Draw } from "../../src/render/canvas/Draw";
import { describe, expect, it, vi } from "vitest";
import { Block } from "../../src/model/block/Block";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Document } from "../../src/model/document/Document";
import { Line } from "../../src/model/line/Line";
import { WordStreamBuilder } from "../../src/model/flatten/WordStreamBuilder";
import { Table, TableCell, TableRow } from "../../src/model/table/Table";
import { Drawing } from "../../src/model/inline/Drawing";
import { PlacedAnchor } from "../../src/model/inline/PlacedAnchor";
import { Word } from "../../src/model/inline/Word";
import { PageSetup } from "../../src/render/page/PageSetup";
import type { StoryEditor } from "../../src/editor/StoryEditor";
import { CaretPos } from "../../src/selection/CaretPos";
import { HitTester, type HitContext } from "../../src/selection/HitTester";
import { DEFAULT_CELL_INSETS } from "../../src/layout/table/TableMetrics";
import { Paginator } from "../../src/layout/page/Paginator";

function paragraph(text: string, id = 1): Paragraph {
  const p = new Paragraph(id);
  const block = new Block();
  block.text = text;
  p.addBlock(block);
  return p;
}

function story(text: string): { document: Document; line: Line } {
  const document = new Document();
  document.addParagraph(paragraph(text));
  new WordStreamBuilder().buildStoryOnly(document);
  const line = new Line();
  line.startNode = document.words.head;
  line.length = document.words.length;
  line.top = 0;
  line.height = 20;
  line.maxCharHeight = 14;
  line.beforeHeight = 2;
  let left = 0;
  document.words.each((node) => {
    node.data.left = left;
    node.data.kernedWidth = node.data.isEnterChar() ? 0 : 10;
    if (!node.data.isEnterChar()) {
      left += 10;
    }
  });
  document.paragraphs.head!.data.lines = [line];
  line.paragraph = document.paragraphs.head!.data;
  return { document, line };
}

function editor(lines: Line[], document?: Document): StoryEditor {
  return { lines, document } as StoryEditor;
}

function page(): PageSetup {
  return new PageSetup({
    width: 400,
    height: 300,
    leftMargin: 40,
    rightMargin: 40,
    headerHeight: 20,
    footerHeight: 20,
    pageGap: 10,
  });
}

describe("HitTester", () => {
  const hit = new HitTester();
  const setup = page();
  const origins = [{ x: 0, y: 0 }];

  it("点中某字：左半边字前，右半边字后", () => {
    const { line } = story("ab");
    const ctx: HitContext = { pageSetup: setup, origins, body: editor([line]) };
    const first = hit.hit(40 + 3, 20 + 8, ctx);
    expect(first?.node?.data.char).toBe("a");
    expect(first?.after).toBe(false);
    const afterA = hit.hit(40 + 8, 20 + 8, ctx);
    expect(afterA?.node?.data.char).toBe("a");
    expect(afterA?.after).toBe(true);
    const b = hit.hit(40 + 13, 20 + 8, ctx);
    expect(b?.node?.data.char).toBe("b");
    expect(b?.after).toBe(false);
  });

  it("行尾落到 \\n，after=false", () => {
    const { line, document } = story("ab");
    const ctx: HitContext = { pageSetup: setup, origins, body: editor([line]) };
    const pos = hit.hit(40 + 25, 20 + 8, ctx);
    expect(pos?.node?.data.char).toBe("\n");
    expect(pos?.after).toBe(false);
    expect(pos?.node).toBe(document.words.tail);
  });

  it("两个单元格各自命中自己的字", () => {
    const cellA = story("A");
    const cellB = story("B");
    const table = twoCells(cellA.document, cellB.document);
    const tableLine = tableLineOf(table);
    const ctx: HitContext = {
      pageSetup: setup,
      origins,
      body: editor([tableLine], hostDoc(table)),
    };

    const tableX = 40;
    const tableY = 20;
    const inA = hit.hit(tableX + DEFAULT_CELL_INSETS.left + 3, tableY + DEFAULT_CELL_INSETS.top + 6, ctx);
    expect(inA?.story.slot).toBe("cell");
    expect(inA?.story.slot === "cell" && inA.story.cell).toBe(table.rows[0].cells[0]);
    expect(inA?.node?.data.char).toBe("A");

    const inB = hit.hit(tableX + 50 + DEFAULT_CELL_INSETS.left + 3, tableY + DEFAULT_CELL_INSETS.top + 6, ctx);
    expect(inB?.story.slot === "cell" && inB.story.cell).toBe(table.rows[0].cells[1]);
    expect(inB?.node?.data.char).toBe("B");
  });

  it("悬停检查图片时不计算普通单元格文字行的坐标", () => {
    const table = twoCells(story("第一格").document, story("第二格").document);
    const ctx: HitContext = {
      pageSetup: setup,
      origins,
      body: editor([tableLineOf(table)], hostDoc(table)),
    };
    const tester = new HitTester();
    const locateCell = vi.spyOn(tester, "cellBoxes");
    expect(tester.pictureAt(48, 28, ctx)).toBeNull();
    expect(locateCell).not.toHaveBeenCalled();
  });

  it("跨格矩形选出包围盒内的格子", () => {
    const cells = [
      [story("a"), story("b")],
      [story("c"), story("d")],
    ];
    const table = grid(cells.map((row) => row.map((item) => item.document)));
    const ctx: HitContext = {
      pageSetup: setup,
      origins,
      body: editor([tableLineOf(table)], hostDoc(table)),
    };
    const from = table.rows[0].cells[0];
    const to = table.rows[1].cells[1];
    const picked = hit.cellsInRect(from, to, ctx);
    expect(picked).toHaveLength(4);
  });

  it("两张表的格子不能拼成一个矩形", () => {
    const a = grid([[story("a").document]]);
    const b = grid([[story("b").document]]);
    const document = new Document();
    for (const table of [a, b]) {
      const paragraph = new Paragraph(document.nextParagraphId());
      paragraph.isTable = true;
      paragraph.table = table;
      document.addParagraph(paragraph);
    }
    const ctx: HitContext = {
      pageSetup: setup,
      origins,
      body: editor([tableLineOf(a), tableLineOf(b)], document),
    };
    const from = a.rows[0].cells[0];
    const to = b.rows[0].cells[0];
    expect(hit.findTable(from, ctx)).toBe(a);
    expect(hit.findTable(to, ctx)).toBe(b);
    expect(hit.cellsInRect(from, to, ctx)).toEqual([]);
  });

  it("页眉 band 可命中", () => {
    const { line } = story("眉");
    const ctx: HitContext = {
      pageSetup: setup,
      origins,
      body: editor([]),
      header: editor([line]),
    };
    const pos = hit.hit(40 + 3, setup.headerTop() + 8, ctx);
    expect(pos?.story.slot).toBe("header");
    expect(pos?.node?.data.char).toBe("眉");
  });

  it("嵌套表格命中内层格子，而不是外层格子", () => {
    const inner = story("N");
    const innerTable = grid([[inner.document]]);
    const innerLine = tableLineOf(innerTable);
    innerLine.top = 0;
    const wrapper = new Document();
    const tablePara = new Paragraph(1);
    tablePara.isTable = true;
    tablePara.table = innerTable;
    tablePara.lines = [innerLine];
    innerLine.paragraph = tablePara;
    wrapper.addParagraph(tablePara);
    const outer = grid([[wrapper]]);
    outer.columnWidths = [80];
    outer.rowHeights = [60];
    const ctx: HitContext = {
      pageSetup: setup,
      origins,
      body: editor([tableLineOf(outer)], hostDoc(outer)),
    };
    const padX = DEFAULT_CELL_INSETS.left;
    const padY = DEFAULT_CELL_INSETS.top;
    const pos = hit.hit(40 + padX + padX + 3, 20 + padY + padY + 6, ctx);
    expect(pos?.story.slot).toBe("cell");
    expect(pos?.story.slot === "cell" && pos.story.cell).toBe(innerTable.rows[0].cells[0]);
    expect(pos?.node?.data.char).toBe("N");
    const boxes = hit.cellBoxes(innerTable.rows[0].cells[0], ctx);
    expect(boxes).toHaveLength(1);
    expect(boxes[0].x).toBe(40 + DEFAULT_CELL_INSETS.left);
    expect(hit.findTable(innerTable.rows[0].cells[0], ctx)).toBe(innerTable);
  });

  it("表格左上角控点命中表格词，续页切片不再放控点", () => {
    const table = grid([[story("a").document]]);
    const line = tableLineOf(table);
    const ctx: HitContext = {
      pageSetup: setup,
      origins,
      body: editor([line], hostDoc(table)),
    };
    const handles = hit.tableHandles(ctx);
    expect(handles).toHaveLength(1);
    const onHandle = hit.hit(handles[0].x + 2, handles[0].y + 2, ctx);
    expect(onHandle?.node?.data.kind).toBe("table");
    expect(onHandle?.node).toBe(line.startNode);
    const inside = hit.hit(handles[0].x + 40, handles[0].y + 40, ctx);
    expect(inside?.node?.data.kind).not.toBe("table");

    line.tableRowFrom = 1;
    expect(hit.tableHandles(ctx)).toHaveLength(0);
  });

  it("正文有行时仍能点中页眉，纸面空白落到最近正文", () => {
    const header = story("眉");
    const body = story("正");
    body.line.top = 0;
    const ctx: HitContext = {
      pageSetup: setup,
      origins,
      body: editor([body.line]),
      header: editor([header.line]),
    };
    const inHeader = hit.hit(40 + 3, setup.headerTop() + 2, ctx);
    expect(inHeader?.story.slot).toBe("header");
    const onPaper = hit.hit(40 + 3, 20 + 80, ctx);
    expect(onPaper?.story.slot).toBe("body");
    expect(onPaper?.node?.data.char).toBe("正");
  });

  it("光标高度跟着当前字，文字落到同一条基线上", () => {
    const { line } = story("Ab");
    const text = line.startNode!;
    const drawing = text.next!;
    text.data.height = 16;
    drawing.data.kind = "drawing";
    drawing.data.height = 80;
    line.maxCharHeight = 80;
    line.beforeHeight = 4;
    line.contentOffsetY = 2;
    const ctx: HitContext = { pageSetup: setup, origins, body: editor([line]) };
    const onText = hit.caretBox(new CaretPos({ slot: "body" }, text, false), ctx)!;
    const onDrawing = hit.caretBox(new CaretPos({ slot: "body" }, drawing, false), ctx)!;
    const baseline = setup.contentTop() + 4 + 2 + 80 * 0.85;
    expect(onText.height).toBe(16);
    expect(onText.y).toBeCloseTo(baseline - 16 * 0.85);
    expect(onDrawing.height).toBe(80);
    expect(onDrawing.y).toBeCloseTo(setup.contentTop() + 4 + 2);
  });

  it("点在文本框内时落到框里的字", () => {
    const inner = story("框");
    const drawing = new Drawing();
    drawing.width = 80;
    drawing.height = 40;
    drawing.shape = {
      preset: "rect",
      insets: { left: 4, top: 4, right: 4, bottom: 4 },
      text: inner.document,
    };
    const block = new Block();
    block.drawing = drawing;
    const hostParagraph = new Paragraph(2);
    hostParagraph.addBlock(block);
    const document = new Document();
    document.addParagraph(hostParagraph);
    new WordStreamBuilder().buildStoryOnly(document);
    const line = new Line();
    line.startNode = document.words.head;
    line.length = document.words.length;
    line.height = 40;
    line.paragraph = hostParagraph;
    hostParagraph.lines = [line];
    document.words.head!.data.left = 0;
    document.words.head!.data.kernedWidth = 80;
    const ctx: HitContext = { pageSetup: setup, origins, body: editor([line], document) };

    const inside = hit.hit(setup.contentLeft() + 7, setup.contentTop() + 10, ctx);
    expect(inside?.story.slot).toBe("textbox");
    expect(inside?.node?.data.char).toBe("框");
    expect(inside?.after).toBe(false);
    const caret = inside ? hit.caretBox(inside, ctx) : null;
    expect(caret?.x).toBe(setup.contentLeft() + 4);

    const outside = hit.hit(setup.contentLeft() + 90, setup.contentTop() + 8, ctx);
    expect(outside?.story.slot).toBe("body");
  });

  it("靠近列线和行线可以拖，页切开的底边不行", () => {
    const table = grid([[story("a").document, story("b").document]]);
    const line = tableLineOf(table);
    const paragraph = new Paragraph(9);
    paragraph.isTable = true;
    paragraph.table = table;
    line.paragraph = paragraph;
    const ctx: HitContext = { pageSetup: setup, origins, body: editor([line]) };
    expect(hit.tableGuide(90, 40, ctx, 4)).toMatchObject({ kind: "column", index: 0 });
    expect(hit.tableGuide(40, 40, ctx, 4)?.kind).toBe("left");
    expect(hit.tableGuide(65, 60, ctx, 4)).toMatchObject({ kind: "row", index: 0 });
    expect(hit.tableGuide(65, 40, ctx, 4)).toBeNull();

    line.height = 20;
    expect(hit.tableGuide(65, 40, ctx, 4)).toBeNull();
    expect(hit.tableGuide(90, 30, ctx, 4)?.kind).toBe("column");
  });

  it("跨页的整行字从重复表头下方开始，点击和光标都落在续页", () => {
    const header = story("表");
    const body = story("续");
    body.line.top = 224;
    const table = grid([[header.document], [body.document]]);
    table.rows[0].header = true;
    table.rowHeights = [25, 310];
    const lines = new Paginator().paginate([tableLineOf(table)], setup.contentHeight);
    const secondPage = setup.height + setup.pageGap;
    const ctx: HitContext = { pageSetup: setup, origins: [...origins, { x: 0, y: secondPage }], body: editor(lines, hostDoc(table)) };
    const x = setup.contentLeft() + DEFAULT_CELL_INSETS.left + 2;
    const top = secondPage + setup.contentTop();
    const resumed = lines.find((line) => line.top >= setup.contentHeight)!;
    expect(resumed.tableClipTop).toBe(230);
    const repeated = hit.hit(x, top + 8, ctx)!;
    const original = hit.hit(x, setup.contentTop() + 8, ctx)!;
    expect(repeated.node?.data.char).toBe("表");
    expect(repeated.equals(original)).toBe(true);
    expect(hit.caretBox(repeated, ctx)!.y - hit.caretBox(original, ctx)!.y).toBe(secondPage);
    expect(hit.wordBox(repeated, ctx)!.y).toBe(top + DEFAULT_CELL_INSETS.top);
    expect(hit.wordBox(repeated, { ...ctx, body: editor(lines.slice(0, 1), hostDoc(table)) })).toEqual(hit.wordBox(original, ctx));
    const selection = new Selection();
    selection.collapse(repeated);
    selection.extendInStory(new CaretPos(repeated.story, repeated.node, true));
    const draw = { setFill: vi.fn(), fillRect: vi.fn() };
    new SelectionPainter(hit).paint(draw as unknown as Draw, selection, ctx);
    expect(draw.fillRect).toHaveBeenCalledTimes(1);
    expect(draw.fillRect.mock.calls[0][1]).toBe(top + DEFAULT_CELL_INSETS.top);
    const picked = hit.hit(x, top + 26, ctx);
    expect(picked?.node?.data.char).toBe("续");
    expect(hit.caretBox(picked!, ctx)?.y).toBe(top + 25);
  });

  it("跨页整格选区只遍历一次，表头副本和正文切片分别绘制", () => {
    const table = grid([[story("标题").document], [story("甲").document], [story("乙").document]]);
    table.rows[0].header = true;
    table.rowHeights = [25, 190, 190];
    const lines = new Paginator().paginate([tableLineOf(table)], setup.contentHeight);
    const ctx = { pageSetup: setup, origins: [...origins, { x: 0, y: setup.height + setup.pageGap }], body: editor(lines, hostDoc(table)) };
    const tester = new HitTester();
    const visit = vi.spyOn(tester, "visitCellBoxes");
    const selection = new Selection();
    selection.useRanges(table.rows.map(row => {
      const cell = row.cells[0];
      const pos = new CaretPos({ slot: "cell", cell }, cell.document.words.head);
      return new SelRange(pos.story, pos, pos, "cell");
    }));
    const draw = { setFill: vi.fn(), fillRect: vi.fn() };
    new SelectionPainter(tester).paint(draw as unknown as Draw, selection, ctx);
    expect(visit).toHaveBeenCalledOnce();
    expect(draw.fillRect.mock.calls.map(([, y, , h]) => [y, h])).toEqual([
      [20, 25], [45, 190], [235, 20], [330, 25], [355, 146],
    ]);
  });

  it("单元格浮动图也能点中", () => {
    const drawing = new Drawing();
    drawing.width = 40;
    drawing.height = 24;
    drawing.position = "anchor";
    const cellDoc = new Document();
    const paragraph = new Paragraph(1);
    const block = new Block();
    block.drawing = drawing;
    paragraph.addBlock(block);
    cellDoc.addParagraph(paragraph);
    new WordStreamBuilder().buildStoryOnly(cellDoc);
    const inner = new Line();
    inner.startNode = cellDoc.words.head;
    inner.length = cellDoc.words.length;
    inner.height = 16;
    inner.paragraph = paragraph;
    paragraph.lines = [inner];
    const placed = new PlacedAnchor(drawing, paragraph);
    placed.width = 40;
    placed.height = 24;
    cellDoc.anchors = [placed];
    const table = grid([[cellDoc, story("b").document]]);
    const line = tableLineOf(table);
    const ctx: HitContext = { pageSetup: setup, origins, body: editor([line], hostDoc(table)) };
    const at = hit.pictureAt(setup.contentLeft() + DEFAULT_CELL_INSETS.left + 8, setup.contentTop() + 8, ctx);
    expect(at?.drawing).toBe(drawing);
    expect(at?.story.slot).toBe("cell");
  });

  it("字高还没量出来时，光标用这一行的字框", () => {
    const { line } = story("a");
    line.maxCharHeight = 14;
    line.beforeHeight = 2;
    const ctx: HitContext = { pageSetup: setup, origins, body: editor([line]) };
    const box = hit.caretBox(new CaretPos({ slot: "body" }, line.startNode, false), ctx)!;
    expect(box.height).toBe(14);
    expect(box.y).toBe(setup.contentTop() + 2);
  });
});

function twoCells(a: Document, b: Document): Table {
  return grid([[a, b]]);
}

function grid(docs: Document[][]): Table {
  const table = new Table();
  table.columnWidths = docs[0].map(() => 50);
  table.rowHeights = docs.map(() => 40);
  docs.forEach((rowDocs, rowIndex) => {
    const row = new TableRow();
    rowDocs.forEach((document, colIndex) => {
      const cell = new TableCell(document);
      cell.rowIndex = rowIndex;
      cell.colIndex = colIndex;
      row.cells.push(cell);
    });
    table.rows.push(row);
  });
  return table;
}

function tableLineOf(table: Table): Line {
  const word = new Word();
  word.kind = "table";
  word.table = table;
  const host = new Document();
  const p = new Paragraph(1);
  p.isTable = true;
  p.table = table;
  host.addParagraph(p);
  host.words.append(word);
  const line = new Line();
  line.type = "table";
  line.startNode = host.words.head;
  line.length = 1;
  line.top = 0;
  line.height = table.rowHeights.reduce((sum, h) => sum + h, 0);
  line.tableRowFrom = 0;
  line.tableRowTo = table.rows.length;
  return line;
}

function hostDoc(table: Table): Document {
  const document = new Document();
  const p = new Paragraph(1);
  p.isTable = true;
  p.table = table;
  document.addParagraph(p);
  return document;
}
