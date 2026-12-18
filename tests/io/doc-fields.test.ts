import { describe, expect, it } from "vitest";
import { BinaryWord, DOC_TABLE, Plc } from "../../src/io/doc/BinaryWord";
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
import { buildFieldView } from "../../src/model/field/FieldDisplay";
import { Line } from "../../src/model/line/Line";
import { assignTocPages, syncToc, tocPageLabel } from "../../src/model/toc/Toc";

function add(doc: Document, ...blocks: Partial<Block>[]) {
  const paragraph = new Paragraph(doc.nextParagraphId());
  for (const block of blocks) paragraph.addBlock(Object.assign(new Block(), block));
  doc.addParagraph(paragraph);
  return paragraph;
}

async function reopen(doc: Document) {
  const result = await new DocReader().read(new DocWriter().write(doc));
  expect(result.warnings).toEqual([]);
  return result.document;
}

describe("Binary DOC fields and bookmarks", () => {
  it("keeps nested TOC links, heading levels and the section after refreshing", async () => {
    const doc = new Document();
    doc.sections = [new Section(), new Section()];
    const chapter = add(doc, { text: "总则" });
    chapter.attrs.outlineLevel = 1;
    add(doc, { text: "范围" }).attrs.outlineLevel = 2;
    syncToc(doc, chapter);
    const paragraphs = doc.paragraphs.toArray();
    paragraphs[1].toc!.pageText = "iii";
    paragraphs[2].toc!.pageText = "12";
    paragraphs[3].attrs.endsSection = true;
    const binary = new BinaryWord(new DocWriter().write(doc));
    const table = new Plc(binary.table(16), 2);
    expect(table.count).toBe(15);
    expect(table.record(0).getUint8(1)).toBe(13);
    expect(table.record(2).getUint8(1)).toBe(88);
    expect(table.record(4).getUint8(1)).toBe(37);
    expect(table.record(6).getUint8(1)).toBe(0xc0);
    expect(table.record(14).getUint8(1)).toBe(0x80);
    for (let i = 0; i < table.count; i++) {
      expect(table.record(i).getUint8(0) & 31).toBe(binary.text.charCodeAt(table.position(i)));
    }
    const back = await reopen(doc);
    const [start, first, second, end, heading, sub] = back.paragraphs.toArray();
    expect(start.toc?.role).toBe("start");
    expect(first.toc).toMatchObject({ role: "entry", level: 1, pageText: "iii", targetId: heading.id });
    expect(second.toc).toMatchObject({ level: 2, pageText: "12", targetId: sub.id });
    expect(second.getFullText()).toBe("范围");
    expect(end.attrs.endsSection).toBe(true);
    sub.blocks[0].text = "适用范围";
    syncToc(back, null);
    const refreshed = await reopen(back);
    expect(refreshed.sections).toHaveLength(2);
    expect(refreshed.paragraphs.toArray()[2].getFullText()).toBe("适用范围");
    expect(refreshed.paragraphs.toArray()[3].attrs.endsSection).toBe(true);
    const modern = await new DocxReader().read(await new DocxWriter().write(refreshed));
    expect(modern.paragraphs.toArray()[2].toc?.targetId).toBe(modern.paragraphs.toArray()[5].id);
  });

  it("keeps DOC field results separate from browser pages until an explicit update", async () => {
    const doc = new Document();
    const chapter = add(doc, { text: "总则" });
    chapter.attrs.outlineLevel = 1;
    const body = add(doc, { text: "正文" });
    syncToc(doc, chapter);
    doc.paragraphs.toArray()[1].toc!.pageText = "XIV";
    const imported = await reopen(doc);
    const [, entry, , heading, text] = imported.paragraphs.toArray();
    text.blocks[0].text = body.getFullText() + "有修改";
    heading.lines = [Object.assign(new Line(), { paragraph: heading, pageIndex: 2, top: 1600 })];
    assignTocPages(imported, 800);
    expect(tocPageLabel(entry.toc!)).toBe("3");
    const copy = await reopen(imported);
    expect(copy.paragraphs.toArray()[1].toc?.pageText).toBe("XIV");
    expect(copy.paragraphs.tail!.data.getFullText()).toBe("正文有修改");
    const converted = await new DocxReader().read(await new DocxWriter().write(imported));
    expect(converted.paragraphs.toArray()[1].toc?.pageText).toBe("XIV");

    syncToc(imported, null);
    assignTocPages(imported, 800);
    expect((await reopen(imported)).paragraphs.toArray()[1].toc?.pageText).toBe("3");
    const updated = await new DocxReader().read(await new DocxWriter().write(imported));
    expect(updated.paragraphs.toArray()[1].toc?.pageText).toBe("3");
  });

  it("retains an inline TOC end without absorbing the next page reference", async () => {
    const doc = new Document();
    const heading = add(doc, { text: "正文" });
    heading.attrs.outlineLevel = 1;
    syncToc(doc, heading);
    const [title, item, end] = doc.paragraphs.toArray();
    doc.removeParagraph(title);
    doc.removeParagraph(end);
    item.toc!.startsField = true;
    item.toc!.omitPage = true;
    heading.addBlock(Object.assign(new Block(), { text: "4", field: "PAGEREF", fieldInstr: "PAGEREF chapter" }));
    const [entry, normal] = (await reopen(doc)).paragraphs.toArray();
    expect(entry.toc).toMatchObject({ startsField: true, omitPage: true, targetId: normal.id });
    expect(normal.toc).toBeUndefined();
    expect(normal.blocks[1].field).toBe("PAGEREF");
  });

  it("round-trips formatted REF results once, adjacent fields separately, and internal links", async () => {
    const doc = new Document();
    const target = add(doc, { text: "甲乙" });
    target.bookmarks.push("段落", "_Ref1");
    const ref = { field: "REF", fieldInstr: "REF _Ref1 \\h" } as const;
    add(doc, { ...ref, text: "甲", style: { bold: true }, startsField: true },
      { ...ref, text: "乙", startsField: false }, { ...ref, text: "甲乙", startsField: true },
      { field: "PAGEREF", fieldInstr: "PAGEREF 段落 \\h", text: "4" },
      { text: "跳转", link: { anchor: "段落" } });
    const binary = new BinaryWord(new DocWriter().write(doc));
    expect(new Plc(binary.table(16), 2).count).toBe(12);
    expect(new Plc(binary.table(DOC_TABLE.bookmarkStarts), 4).count).toBe(2);
    const result = await reopen(await reopen(doc));
    const [first, second] = result.paragraphs.toArray();
    expect(first.bookmarks).toEqual(target.bookmarks);
    expect(second.blocks.slice(0, 3).map(b => b.startsField)).toEqual([true, false, true]);
    expect(second.blocks[0].style.bold).toBe(true);
    expect(second.blocks[3].fieldInstr).toBe("PAGEREF 段落 \\h");
    expect(second.blocks[4].link).toEqual({ anchor: "段落" });
    const view = buildFieldView(result, [], [], 1000);
    expect(second.blocks.map(b => view.text.get(b) ?? b.text).join("")).toBe("甲乙甲乙4跳转");
  });

  it("keeps SEQ switches and restarts numbering at a new chapter", async () => {
    const doc = new Document();
    const seq = { field: "SEQ", fieldInstr: "SEQ 图 \\* ARABIC \\s 1", text: "" } as const;
    for (const title of ["第一章", "第二章"]) {
      add(doc, { text: title }).attrs.outlineLevel = 1;
      add(doc, { field: "STYLEREF", fieldInstr: "STYLEREF 1 \\s", text: "1" }, seq);
      add(doc, seq);
    }
    add(doc, { ...seq, text: "8" });
    const output = await reopen(doc);
    const view = buildFieldView(output, [], [], 1000);
    const blocks = output.paragraphs.toArray().flatMap(p => p.blocks);
    expect(blocks[1].fieldInstr).toBe("STYLEREF 1 \\s");
    expect(blocks.filter(b => b.field === "SEQ").map(b => view.text.get(b))).toEqual(["1", "2", "1", "2", "8"]);
  });

  it("skips empty numbered headings and keeps the section boundary only on the last TOC paragraph", () => {
    const doc = new Document();
    const chapter = add(doc, { text: "总则" });
    chapter.attrs.outlineLevel = 1;
    const blank = add(doc, { text: "" });
    blank.attrs.outlineLevel = 1;
    blank.attrs.titleSerial = { label: "2.", serial: 2, ilvl: 0, numFmt: "decimal", lvlText: "%1.", start: 1 };
    syncToc(doc, chapter);
    const entries = doc.paragraphs.toArray().filter(p => p.toc?.role === "entry");
    expect(entries).toHaveLength(1);
    entries[0].attrs.endsSection = true;
    syncToc(doc, null);
    expect(doc.paragraphs.toArray().filter(p => p.attrs.endsSection).map(p => p.toc?.role)).toEqual(["end"]);
  });

  it("warns on a broken bookmark PLC but still displays the reference", async () => {
    const doc = new Document();
    add(doc, { text: "目标" }).bookmarks.push("_Ref1");
    add(doc, { field: "REF", fieldInstr: "REF _Ref1", text: "目标" });
    const bytes = new DocWriter().write(doc);
    const file = new CompoundFile(bytes);
    const word = file.read("WordDocument")!;
    new DataView(word.buffer, word.byteOffset).setUint32(154 + 8 * DOC_TABLE.bookmarkEnds + 4, 0, true);
    const result = await new DocReader().read(writeCompound(word, file.read("1Table")!, file.read("Data")!));
    expect(result.warnings).toContain("部分书签");
    expect(result.document.paragraphText()).toEqual(["目标", "目标"]);
  });

  it("keeps cached text without emitting unsafe field instructions", async () => {
    const doc = new Document();
    add(doc, { field: "REF", fieldInstr: "DDEAUTO test", text: "原文" },
      { field: "PAGE", fieldInstr: "PAGE\x13bad", text: "3" }, { link: { url: "file:///example" }, text: "链接" });
    const binary = new BinaryWord(new DocWriter().write(doc));
    expect(binary.table(16)).toHaveLength(0);
    expect((await reopen(doc)).paragraphText()).toEqual(["原文3链接"]);
  });
});
