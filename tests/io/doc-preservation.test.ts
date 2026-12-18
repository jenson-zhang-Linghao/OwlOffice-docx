import { describe, expect, it } from "vitest";
import { CompoundFile } from "../../src/io/doc/CompoundFile";
import { DOCUMENT_SUMMARY, SUMMARY } from "../../src/io/doc/DocMetadata";
import { docSaveWarnings } from "../../src/io/doc/DocSaveWarnings";
import { DocReader } from "../../src/io/doc/DocReader";
import { DocWriter } from "../../src/io/doc/DocWriter";
import { writeCompound } from "../../src/io/doc/writer/CompoundWriter";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Block } from "../../src/model/block/Block";
import { Document } from "../../src/model/document/Document";
import { Section } from "../../src/model/document/Section";
import { Drawing } from "../../src/model/inline/Drawing";
import { EMPTY_INSETS, type ShapePreset } from "../../src/model/graphic/Shape";
import { Table, TableCell, TableRow } from "../../src/model/table/Table";
import type { Draw } from "../../src/render/canvas/Draw";
import { paintShape } from "../../src/render/graphic/ShapePainter";

function story() {
  const doc = new Document();
  const p = new Paragraph(1);
  p.addBlock(Object.assign(new Block(), { text: "文档" }));
  doc.addParagraph(p);
  return doc;
}

function shape(preset: ShapePreset) {
  const drawing = new Drawing();
  drawing.position = "anchor";
  drawing.width = 80;
  drawing.height = 36;
  drawing.anchorSet = { left: 12, top: 3, wrapType: "none" };
  drawing.shape = { preset, line: "#123456", lineWidth: 2, insets: { ...EMPTY_INSETS } };
  return drawing;
}

async function reopen(doc: Document) {
  const result = await new DocReader().read(new DocWriter().write(doc));
  expect(result.warnings).toEqual([]);
  return result.document;
}

describe("DOC 保存完整性", () => {
  it("编辑后保留两组属性原始字节，摘要中的中文和日期可读", async () => {
    const doc = story();
    doc.props = { title: "中文标题 🐱", creator: "文档作者", created: new Date("2023-04-05T01:02:03.456Z") };
    const file = new CompoundFile(new DocWriter().write(doc));
    const summary = file.read(SUMMARY)!;
    expect(summary.length).toBeLessThan(4096);
    const documentSummary = summary.slice();
    documentSummary.set([2, 0xd5, 0xcd, 0xd5, 0x9c, 0x2e, 0x1b, 0x10, 0x93, 0x97, 8, 0, 0x2b, 0x2c, 0xf9, 0xae], 28);
    const bytes = writeCompound(file.read("WordDocument")!, file.read("1Table")!, file.read("Data")!, { summary, documentSummary });
    const { document, warnings } = await new DocReader().read(bytes);
    expect(warnings).toEqual([]);
    expect(document.props).toEqual(doc.props);
    document.paragraphs.head!.data.blocks[0].text = "编辑后";
    const saved = new CompoundFile(new DocWriter().write(document));
    expect(saved.read(SUMMARY)).toEqual(summary);
    expect(saved.read(DOCUMENT_SUMMARY)).toEqual(documentSummary);
    expect((await reopen(document)).paragraphText()).toEqual(["编辑后"]);
    expect(new CompoundFile(new DocWriter().write(story())).has(SUMMARY)).toBe(false);
  });

  it.each([63, 64, 4095, 4096, 8560])("流长度 %i 时按原长度分配目录和扇区", size => {
    const bytes = new Uint8Array(size).fill(123);
    const empty = new Uint8Array();
    const file = new CompoundFile(writeCompound(empty, empty, empty, { documentSummary: bytes }));
    expect(file.read(DOCUMENT_SUMMARY)).toEqual(bytes);
    expect(file.has(SUMMARY)).toBe(false);
  });

  it("可选属性损坏时继续读取正文，提示并跳过损坏的流", async () => {
    const file = new CompoundFile(new DocWriter().write(story()));
    const bytes = writeCompound(file.read("WordDocument")!, file.read("1Table")!, file.read("Data")!, { summary: Uint8Array.of(0xff) });
    const { document, warnings } = await new DocReader().read(bytes);
    expect(warnings).toEqual(["部分文档属性"]);
    expect(docSaveWarnings(document)).toEqual(warnings);
    expect(document.paragraphText()).toEqual(["文档"]);
    expect(new CompoundFile(new DocWriter().write(document)).has(SUMMARY)).toBe(false);
  });

  it("保留不等宽分栏、装订线、字符间距及启用修订时的对称页边距", async () => {
    const doc = story(), section = new Section();
    doc.sections = [section];
    doc.mirrorMargins = doc.trackRevisions = doc.gutterAtTop = true;
    section.gutterPx = 16;
    section.rtlGutter = true;
    section.gridCharSpace = -2048;
    section.columns = { count: 2, equalWidth: false, separator: true, items: [{ widthPx: 220, spacingPx: 12 }, { widthPx: 300 }] };
    const saved = await reopen(doc);
    expect(saved).toMatchObject({ mirrorMargins: true, trackRevisions: true, gutterAtTop: true });
    expect(saved.sections[0]).toMatchObject({ gutterPx: 16, rtlGutter: true, gridCharSpace: -2048, columns: section.columns });
    section.columns = { count: 3, equalWidth: true, spacingPx: 24, items: [] };
    expect((await reopen(doc)).sections[0].columns).toMatchObject(section.columns);
  });

  it("没有图片库时也可保留独立形状、表格内斜线及其方向", async () => {
    const doc = story(), table = new Table(), row = new TableRow(), cell = new TableCell(story());
    row.cells.push(cell);
    table.rows.push(row);
    doc.addParagraph(Object.assign(new Paragraph(2), { table, isTable: true }));
    const rect = shape("rect"), line = shape("line");
    rect.shape!.fill = "#34adbc";
    rect.rotation = 15;
    line.flipV = true;
    doc.paragraphs.head!.data.addBlock(Object.assign(new Block(), { drawing: rect }));
    cell.document.paragraphs.head!.data.addBlock(Object.assign(new Block(), { drawing: line }));
    const result = await reopen(doc);
    expect(result.paragraphs.head!.data.blocks[1].drawing).toMatchObject({ shape: rect.shape, rotation: 15 });
    const item = result.paragraphs.toArray()[1].table!.rows[0].cells[0].document.paragraphs.head!.data.blocks[1].drawing!;
    expect(item).toMatchObject({ shape: line.shape, flipV: true, anchorSet: line.anchorSet });
    const coords: number[][] = [];
    const draw = { setStroke() {}, beginPath() {}, stroke() {}, moveTo: (...p: number[]) => coords.push(p), lineTo: (...p: number[]) => coords.push(p) };
    paintShape(draw as unknown as Draw, item, 5, 9);
    expect(coords).toEqual([[5, 9], [85, 45]]);
  });

  it("内嵌图片保留旋转与翻转", async () => {
    const doc = story();
    const drawing = Object.assign(new Drawing(), {
      width: 30, height: 40, flipH: true, flipV: true, rotation: -22.5,
      url: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aCf0AAAAASUVORK5CYII=",
    });
    doc.paragraphs.head!.data.addBlock(Object.assign(new Block(), { drawing }));
    expect((await reopen(doc)).paragraphs.head!.data.blocks[1].drawing).toMatchObject({ rotation: -22.5, flipH: true, flipV: true });
  });

  it("检查表格和页眉内的风险，避免重复提示", () => {
    const doc = story(), table = new Table(), row = new TableRow(), section = new Section();
    doc.sections = [section];
    table.anchorType = "relative";
    table.layout = "autofit";
    for (let i = 0; i < 2; i++) row.cells.push(Object.assign(new TableCell(story()), { textDirection: "tbRl" }));
    table.rows.push(row);
    doc.addParagraph(Object.assign(new Paragraph(2), { table, isTable: true }));
    const header = story();
    header.paragraphs.head!.data.blocks[0].field = "DATE";
    section.headers.set("default", header);
    expect(docSaveWarnings(doc)).toEqual(["浮动表格位置", "单元格竖排文字", "部分域或链接"]);
  });
});
