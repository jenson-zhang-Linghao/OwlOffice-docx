import { describe, expect, it } from "vitest";
import { legacyDocFixture } from "../fixtures/legacy-doc";
import { DOC_TABLE } from "../../src/io/doc/BinaryWord";
import { CompoundFile } from "../../src/io/doc/CompoundFile";
import { writeCompound } from "../../src/io/doc/writer/CompoundWriter";
import { DocReader } from "../../src/io/doc/DocReader";
import { DocWriter } from "../../src/io/doc/DocWriter";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { Block } from "../../src/model/block/Block";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Document } from "../../src/model/document/Document";
import { Section } from "../../src/model/document/Section";
import { eachBlock } from "../../src/model/review/Review";
import { Table, TableCell, TableColumn, TableRow } from "../../src/model/table/Table";

function add(doc: Document, ...blocks: Partial<Block>[]) {
  const p = new Paragraph(doc.nextParagraphId());
  for (const block of blocks) p.addBlock(Object.assign(new Block(), block));
  doc.addParagraph(p);
  return p;
}

function selected(doc: Document, id: string) {
  let text = "";
  eachBlock(doc, b => { if (b.commentIds?.includes(id)) text += b.text; });
  return text;
}

function patchTable(doc: Document, edits: [number, number][]) {
  const file = new CompoundFile(new DocWriter().write(doc));
  const word = file.read("WordDocument")!;
  const table = file.read("1Table")!;
  const fib = new DataView(word.buffer, word.byteOffset, word.byteLength);
  const view = new DataView(table.buffer, table.byteOffset, table.byteLength);
  for (const [index, value] of edits) view.setUint32(fib.getUint32(154 + 8 * index, true), value, true);
  return writeCompound(word, table, file.read("Data")!);
}

async function reopen(doc: Document) {
  const result = await new DocReader().read(new DocWriter().write(doc));
  expect(result.warnings).toEqual([]);
  return result.document;
}

describe("Binary DOC comments and notes", () => {
  it("keeps point comments and nested ranges across paragraphs in reference order", async () => {
    const doc = new Document();
    const date = "2026-12-17T01:21:00.000Z";
    doc.comments = [
      { id: "8", author: "作者甲", initials: "甲", date, text: "跨段\n第二行" },
      { id: "0", author: "作者乙", text: "内部批注" },
      { id: "5", author: "作者甲", text: "无选区" },
    ];
    add(doc, { text: "😀" }, { text: "开始", commentIds: ["8"] },
      { text: "内部", commentIds: ["8", "0"] }, { text: "2", commentRef: "0" });
    add(doc, { text: "结束", commentIds: ["8"] }, { text: "1", commentRef: "8" },
      { text: "末尾" }, { text: "3", commentRef: "5" });
    const output = await reopen(await reopen(doc));
    expect(output.adjustLineHeightInTable).toBe(false);
    expect(output.comments).toEqual([
      { ...doc.comments[1], id: "1" }, { ...doc.comments[0], id: "2" }, { ...doc.comments[2], id: "3" },
    ]);
    expect(selected(output, "1")).toBe("内部");
    expect(selected(output, "2")).toBe("开始内部结束");
    expect(selected(output, "3")).toBe("");
    expect(output.paragraphText()).toEqual(["😀开始内部1", "结束2末尾3"]);
  });

  it("finds comment edges inside one formatting run and after a supplementary character", async () => {
    const doc = new Document();
    doc.comments = [{ id: "1", author: "A", text: "partial selection" }];
    add(doc, { text: "🌏abcde", commentIds: ["1"] }, { text: "1", commentRef: "1" });
    // Emulate an external writer whose bookmark does not align with the CHPX.
    const data = patchTable(doc, [[DOC_TABLE.commentStarts, 3], [DOC_TABLE.commentEnds, 6]]);
    const result = await new DocReader().read(data);
    expect(selected(result.document, "1")).toBe("bcd");
    expect(result.document.paragraphText()).toEqual(["🌏abcde1"]);
  });

  it("keeps comment anchors in cells with headers, footnotes, and endnotes in separate stories", async () => {
    const doc = new Document();
    doc.adjustLineHeightInTable = true;
    doc.comments = [{ id: "3", author: "审阅人", text: "表格批注" }];
    doc.footnotes = [{ id: "4", text: "second" }, { id: "5", text: "第一行\n下一行" }];
    doc.endnotes = [{ id: "4", text: "尾注🌏" }];
    const section = new Section();
    const header = new Document();
    add(header, { text: "页眉" }, { text: "2", field: "PAGE" });
    section.headers.set("default", header);
    doc.sections.push(section);
    add(doc, { text: "正文" }, { footnoteId: "5" }, { endnoteId: "4" });
    const table = new Table();
    table.columns.push(Object.assign(new TableColumn(), { width: 120 }));
    const row = new TableRow();
    const cell = new Document();
    add(cell, { text: "单元格", commentIds: ["3"] }, { commentRef: "3" }, { footnoteId: "4" });
    row.cells.push(new TableCell(cell));
    table.rows.push(row);
    Object.assign(add(doc), { table, isTable: true });
    const output = await reopen(doc);
    expect(output.adjustLineHeightInTable).toBe(true);
    expect(output.header()?.paragraphText()).toEqual(["页眉2"]);
    expect(output.header()?.paragraphs.head?.data.blocks[1].field).toBe("PAGE");
    expect(output.footnotes.map(note => note.text)).toEqual(["第一行\n下一行", "second"]);
    expect(output.endnotes[0].text).toBe("尾注🌏");
    expect(output.comments[0].text).toBe("表格批注");
    expect(selected(output, "1")).toBe("单元格");
    expect(output.paragraphs.toArray()[1].table?.rows[0].cells[0].document.paragraphText()).toEqual(["单元格12"]);
    const modern = await new DocxReader().read(await new DocxWriter().write(output));
    expect(modern.comments[0].text).toBe("表格批注");
    expect(modern.footnotes).toEqual(output.footnotes);
    expect(modern.endnotes).toEqual(output.endnotes);
    expect(selected(modern, "1")).toBe("单元格");
  });

  it("reports a broken bookmark without losing the text, author or comment reference", async () => {
    const doc = new Document();
    doc.comments = [{ id: "1", author: "A", text: "remark" }];
    add(doc, { text: "body", commentIds: ["1"] }, { commentRef: "1" });
    const data = patchTable(doc, [[DOC_TABLE.commentEnds, 0xffffffff]]);
    const result = await new DocReader().read(data);
    expect(result.warnings).toContain("部分批注、脚注或尾注");
    expect(result.document.comments).toMatchObject(doc.comments);
    expect(result.document.paragraphText()).toEqual(["body1"]);
    expect(selected(result.document, "1")).toBe("");
  });

  it("rejects missing references instead of writing orphaned notes or visible number text", () => {
    const doc = new Document();
    add(doc, { text: "1", footnoteId: "9" });
    expect(() => new DocWriter().write(doc)).toThrow(/DOCX/);
    doc.footnotes = [{ id: "9", text: "one" }];
    doc.comments = [{ id: "5", text: "missing", author: "A" }];
    expect(() => new DocWriter().write(doc)).toThrow(/DOCX/);
  });
});

describe("Binary DOC tracked changes", () => {
  it("reads a hand-built deletion in a 0Table DOC without a save ID and warns on a revised paragraph mark", async () => {
    const data = legacyDocFixture();
    const file = new DataView(data);
    const table = 4 * 512;
    const word = 5 * 512;
    const pairs = word + 154;
    file.setUint8(table + 64 + 5, 0x80);
    // Reserve the last 26 bytes of the mini stream for SttbfRMark.
    file.setUint32(pairs + 31 * 8 + 4, 374, true);
    file.setUint32(pairs + 51 * 8, 438, true);
    file.setUint32(pairs + 51 * 8 + 4, 26, true);
    new Uint8Array(data, table + 438, 26).set([
      255, 255, 2, 0, 0, 0, 7, 0, 85, 0, 110, 0, 107, 0, 110, 0, 111, 0, 119, 0, 110, 0, 1, 0, 65, 0,
    ]);
    const chpx = word + 1024;
    new Uint8Array(data, chpx + 488, 8).set([7, 0, 8, 1, 0x63, 0x48, 1, 0]);
    const { document, warnings } = await new DocReader().read(data);
    expect(document.trackRevisions).toBe(true);
    expect(warnings).toContain("部分修订信息");
    const blocks = document.paragraphs.head!.data.blocks;
    expect(blocks[0].revision).toMatchObject({ kind: "del", author: "A" });
    expect(blocks.every(b => b.revision?.id === blocks[0].revision?.id)).toBe(true);
  });

  it("keeps tracking independent of existing marks, including after switching it off", async () => {
    const doc = new Document();
    doc.trackRevisions = true;
    const p = add(doc, { text: "原文" });
    expect((await reopen(doc)).trackRevisions).toBe(true);
    doc.trackRevisions = false;
    const date = "2026-12-17T08:13:59.123Z";
    const insert = { kind: "ins", id: "19", author: "审阅人", date } as const;
    p.addBlock(Object.assign(new Block(), { text: "甲", revision: insert, style: { bold: true } }));
    p.addBlock(Object.assign(new Block(), { text: "乙", revision: insert }));
    p.addBlock(Object.assign(new Block(), { text: "丙", revision: { ...insert, id: "20" } }));
    p.addBlock(Object.assign(new Block(), { text: "旧", revision: { kind: "del", id: "21", author: "Lee", date } }));
    const output = await reopen(doc);
    expect(output.trackRevisions).toBe(false);
    const blocks = output.paragraphs.head!.data.blocks;
    expect(blocks[0].revision).toBeUndefined();
    expect(blocks[1].style.bold).toBe(true);
    expect(blocks[1].revision).toMatchObject({ kind: "ins", author: "审阅人", date: "2026-12-17T08:13:00.000Z" });
    expect(blocks[2].revision).toEqual(blocks[1].revision);
    expect(blocks[3].revision?.id).not.toBe(blocks[2].revision?.id);
    expect(blocks[4].revision).toMatchObject({ kind: "del", author: "Lee", date: "2026-12-17T08:13:00.000Z" });
    const modern = await new DocxReader().read(await new DocxWriter().write(output));
    expect(modern.paragraphs.head!.data.blocks.find(b => b.text === "旧")?.revision?.kind).toBe("del");
  });

  it("retains both the comment range and revision through character formatting page boundaries", async () => {
    const doc = new Document();
    doc.comments = [{ id: "5", author: "甲", text: "核对" }];
    const revision = { kind: "ins", id: "7", author: "乙" } as const;
    const p = add(doc);
    for (let i = 0; i < 100; i++) {
      p.addBlock(Object.assign(new Block(), { text: "字", revision, style: { bold: !!(i % 2) }, commentIds: ["5"] }));
    }
    p.addBlock(Object.assign(new Block(), { text: "1", commentRef: "5" }));
    const output = await reopen(doc);
    expect(selected(output, "1")).toEqual("字".repeat(100));
    const blocks = output.paragraphs.head!.data.blocks;
    expect(blocks[0].revision).toMatchObject({ author: "乙", kind: "ins" });
    expect(blocks.slice(0, 100).every(b => b.revision?.id === blocks[0].revision?.id)).toBe(true);
    expect(blocks.at(-1)?.revision).toBeUndefined();
  });

  it("keeps marked text if the revision author table is corrupt", async () => {
    const doc = new Document();
    add(doc, { text: "原文", revision: { kind: "del", id: "8", author: "甲" } });
    const result = await new DocReader().read(patchTable(doc, [[DOC_TABLE.revisionAuthors, 0]]));
    expect(result.warnings).toContain("部分修订信息");
    expect(result.document.paragraphText()).toEqual(["原文"]);
    expect(result.document.paragraphs.head!.data.blocks[0].revision?.kind).toBe("del");
  });
});
