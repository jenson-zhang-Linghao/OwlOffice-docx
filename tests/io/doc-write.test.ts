import { halfPointToPx, twipToPx } from "../../src/shared/units";
import { describe, expect, it } from "vitest";
import { BinaryWord, DOC_TABLE, readSprms } from "../../src/io/doc/BinaryWord";
import { CompoundFile } from "../../src/io/doc/CompoundFile";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { DocWriter } from "../../src/io/doc/DocWriter";
import { DocReader } from "../../src/io/doc/DocReader";
import { writeCompound } from "../../src/io/doc/writer/CompoundWriter";
import { Document } from "../../src/model/document/Document";
import { Section } from "../../src/model/document/Section";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Block } from "../../src/model/block/Block";
import { Drawing } from "../../src/model/inline/Drawing";
import { Table, TableCell, TableColumn, TableRow } from "../../src/model/table/Table";
import { legacyDocFixture } from "../fixtures/legacy-doc";

const png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aCf0AAAAASUVORK5CYII=";

function paragraph(text: string) {
  const p = new Paragraph(1);
  p.addBlock(Object.assign(new Block(), { text }));
  return p;
}

function story(text: string) {
  const doc = new Document();
  doc.addParagraph(paragraph(text));
  return doc;
}

async function reopen(doc: Document) {
  const bytes = new DocWriter().write(doc);
  expect(DocReader.matches(bytes)).toBe(true);
  const imported = await new DocReader().read(bytes);
  expect(imported.warnings).toEqual([]);
  return imported.document;
}

describe("Word binary export", () => {
  it.each([true, false])("keeps punctuation kerning (%s), compression and Word hyphen codes independent", async enabled => {
    const doc = story("甲，乙 A\u2011B\u00adC");
    doc.kernPunctuation = enabled;
    doc.characterSpacingControl = "compressPunctuation";
    const binary = new BinaryWord(new DocWriter().write(doc));
    expect(binary.table(DOC_TABLE.settings)[90]).toBe(enabled ? 3 : 2);
    expect(binary.text).toContain("A\x1eB\x1fC");
    const result = await reopen(doc);
    expect(result.kernPunctuation).toBe(enabled);
    expect(result.characterSpacingControl).toBe("compressPunctuation");
    expect(result.paragraphText()).toEqual(doc.paragraphText());
  });

  it("preserves paragraph mark metrics independently from the last text run", async () => {
    const doc = story("末尾");
    const p = doc.paragraphs.head!.data;
    p.blocks[0].style = { fontSizeHalfPoint: 20 };
    p.paragraphMarkStyle = { fontSizeHalfPoint: 32, bold: true };
    const result = (await reopen(await reopen(doc))).paragraphs.head!.data;
    expect(result.blocks[0].style.fontSizeHalfPoint).toBe(20);
    expect(result.paragraphMarkStyle).toMatchObject(p.paragraphMarkStyle);
  });

  it("writes both logical and legacy indents for hanging list labels", async () => {
    const doc = story("列表");
    const indent = { leftTwip: 980, rightTwip: 120, hangingTwip: 420 };
    doc.numbering.setLevel("4", "0", { ...indent, start: 1, numFmt: "decimal", lvlText: "%1." });
    doc.paragraphs.head!.data.attrs = { numId: "4", ilvl: "0" };
    const levels = new BinaryWord(new DocWriter().write(doc)).listLevels();
    const properties = readSprms(levels.subarray(28, 28 + levels[25]));
    const values = new Map(properties.map(p => [p.code, p.operand.getInt16(0, true)]));
    expect([0x840f, 0x845e, 0x840e, 0x845d, 0x8411, 0x8460].map(code => values.get(code)))
      .toEqual([980, 980, 120, 120, -420, -420]);
    expect((await reopen(doc)).numbering.getLevel("1", "0")).toMatchObject(indent);
  });

  it("writes edited legacy text and direct formatting over multiple FKPs", async () => {
    const { document: doc } = await new DocReader().read(legacyDocFixture());
    const first = doc.paragraphs.head!.data;
    first.attrs = { textAlign: "center", line: "300", lineRule: "exact", hangingTwip: 180, keepNext: "1" };
    first.blocks[0].style = { ...first.blocks[0].style, wEastAsia: "宋体", color: "#1a7f99", fontSizeHalfPoint: 28, fontSizePx: halfPointToPx(28) };
    for (let i = 0; i < 120; i++) {
      const p = paragraph("修改 🌏\t" + i + "\n第二行");
      p.blocks[0].style = { italic: i % 2 === 0, fontFamily: "Arial" };
      doc.addParagraph(p);
    }
    const output = await reopen(doc);
    expect(output.paragraphText()).toEqual(doc.paragraphText());
    expect(output.paragraphs.head!.data.attrs).toMatchObject(first.attrs);
    expect(output.paragraphs.head!.data.blocks[0].style).toMatchObject(first.blocks[0].style);
    expect(output.paragraphs.toArray()[119].blocks[0].style).toMatchObject({ italic: true, wAscii: "Arial" });
  });

  it("keeps section breaks, bands, page fields, numbering, hyperlinks and pictures", async () => {
    const doc = story("第一节");
    const first = doc.paragraphs.head!.data;
    first.attrs.endsSection = true;
    first.blocks[0].link = { url: "https://example.com" };
    const a = new Section(), b = new Section();
    doc.sections = [a, b];
    a.headers.set("default", story("页眉"));
    const footer = story("3");
    footer.paragraphs.head!.data.blocks[0].field = "PAGE";
    b.footers.set("default", footer);
    b.pageNumStart = 3;
    b.pageWidthPx = 800;
    b.leftMarginPx = 70;
    const second = paragraph("第二节");
    second.attrs = { numId: "42", ilvl: "1" };
    doc.numbering.setLevel("42", "1", { start: 2, numFmt: "decimal", lvlText: "%1.%2." });
    const picture = new Drawing();
    picture.width = 96;
    picture.height = 48;
    picture.url = png;
    second.addBlock(Object.assign(new Block(), { drawing: picture }));
    second.addBlock(Object.assign(new Block(), { charType: "page" }));
    doc.addParagraph(second);
    const result = await reopen(doc);
    expect(result.sections).toHaveLength(2);
    expect(result.sections[0].headers.get("default")?.paragraphText()).toEqual(["页眉"]);
    expect(result.sections[1]).toMatchObject({ pageNumStart: 3, pageWidthPx: 800, leftMarginPx: 70 });
    expect(result.footer()?.paragraphs.head?.data.blocks[0].field).toBe("PAGE");
    expect(result.paragraphs.head?.data.blocks[0].link).toEqual(first.blocks[0].link);
    const end = result.paragraphs.tail!.data;
    expect(result.numbering.getLevel(end.attrs.numId!, "1")).toMatchObject({ start: 2, lvlText: "%1.%2." });
    expect(end.blocks[1].drawing).toMatchObject({ width: 96, height: 48, url: picture.url });
    expect(end.blocks[2].charType).toBe("page");
  });

  it("keeps nonprinting image prefixes separate from ordinary slashes and adjacent images", async () => {
    const doc = story("/");
    const p = doc.paragraphs.head!.data;
    const insert = (prefix = false) => {
      const drawing = Object.assign(new Drawing(), { width: 96, height: 48, url: png });
      if (prefix) drawing.docPicturePrefix = { fontSizeHalfPoint: 28 };
      p.addBlock(Object.assign(new Block(), { drawing }));
    };
    insert();
    insert(true);
    insert();
    const copy = await reopen(await reopen(doc));
    const blocks = copy.paragraphs.head!.data.blocks;
    expect(copy.paragraphs.head!.data.getFullText()).toBe("/");
    expect(blocks.filter(b => b.drawing).map(b => b.drawing!.docPicturePrefix?.fontSizeHalfPoint))
      .toEqual([undefined, 28, undefined]);
    const binary = new BinaryWord(new DocWriter().write(copy));
    expect(binary.text).toBe("/\x01/\x01\x01\r");
    expect(binary.characterAt(0).properties.some(p => p.code === 0x0855)).toBe(false);
    const special = binary.characterAt(2).properties;
    expect(special.find(p => p.code === 0x0855)?.operand.getUint8(0)).toBe(1);
    expect(special.find(p => p.code === 0x6a03)?.operand.getUint32(0, true)).toBe(0);
    const modern = await new DocxReader().read(await new DocxWriter().write(copy));
    expect(modern.paragraphs.head!.data.getFullText()).toBe("/");
    expect(modern.paragraphs.head!.data.blocks.filter(b => b.drawing)).toHaveLength(3);
  });

  it("keeps floating pictures anchored in reading order independently of the stacking order", async () => {
    const doc = story("正文🌏");
    const first = doc.paragraphs.head!.data;
    const picture = Object.assign(new Drawing(), {
      position: "anchor" as const, sourceUrl: png, width: 100, height: 50, url: png,
      anchorSet: {
        leftFrom: "column", topFrom: "paragraph", left: -2, top: 3, zIndex: 1,
        wrapType: "through" as const, wrapSide: "largest" as const,
        distLeft: 7, distRight: 9, distTop: 2, distBottom: 3,
      },
    });
    first.addBlock(Object.assign(new Block(), { drawing: picture }));
    const behind = Object.assign(new Drawing(), {
      position: "anchor" as const, sourceUrl: png, width: 200, height: 110, url: png,
      anchorSet: {
        leftFrom: "page", topFrom: "page", left: 72, top: 48, zIndex: 0,
        wrapType: "none" as const, behind: true,
      },
      rotation: 45, flipH: true,
    });
    first.addBlock(Object.assign(new Block(), { drawing: behind }));
    first.addBlock(Object.assign(new Block(), { drawing: Object.assign(new Drawing(), { width: 50, height: 30, url: png }) }));
    const bytes = new DocWriter().write(doc);
    const binary = new BinaryWord(bytes);
    expect(binary.text).toBe("正文🌏\x08\x08\x01\r");
    const art = binary.table(DOC_TABLE.drawings);
    // The two differently sized floating pictures share one image in the store.
    const store = 16 + new DataView(art.buffer, art.byteOffset).getUint32(12, true);
    expect(new DataView(art.buffer, art.byteOffset).getUint16(store, true) >> 4).toBe(1);
    const result = await reopen(await reopen(doc));
    const p = result.paragraphs.head!.data;
    expect(p.hasAnchor).toBe(true);
    expect(p.blocks[1].drawing).toMatchObject(picture);
    expect(p.blocks[2].drawing).toMatchObject(behind);
    expect(p.blocks[3].drawing).toMatchObject({ position: "inline", url: png });
  });

  it("resolves header and footer anchors relative to their own story", async () => {
    const doc = story("正文");
    const section = new Section();
    doc.sections.push(section);
    const header = story("header");
    const footer = story("footer");
    const anchor = { leftFrom: "margin", leftAlign: "center", topFrom: "margin", topAlign: "bottom", wrapType: "nowrap" as const };
    const image = Object.assign(new Drawing(), { position: "anchor" as const, sourceUrl: png, width: 30, height: 15, url: png, anchorSet: anchor });
    header.paragraphs.head!.data.addBlock(Object.assign(new Block(), { drawing: image }));
    const other = Object.assign(new Drawing(), image, { width: 40, anchorSet: { ...anchor, wrapType: "tight" } });
    footer.paragraphs.head!.data.addBlock(Object.assign(new Block(), { drawing: other }));
    section.headers.set("default", header);
    section.footers.set("default", footer);
    const result = await reopen(doc);
    expect(result.header()?.paragraphs.head!.data.blocks[1].drawing).toMatchObject(image);
    expect(result.footer()?.paragraphs.head!.data.blocks[1].drawing).toMatchObject(other);
    expect(result.paragraphText()).toEqual(["正文"]);
  });

  it("retains empty paragraph metrics and the table line-height compatibility flag", async () => {
    const doc = story("");
    doc.adjustLineHeightInTable = true;
    const style = { fontSizeHalfPoint: 28, wEastAsia: "黑体", bold: true };
    doc.paragraphs.head!.data.blocks[0].style = style;
    const result = await reopen(doc);
    expect(result.adjustLineHeightInTable).toBe(true);
    expect(result.paragraphs.head!.data.blocks[0].style).toMatchObject(style);
    result.adjustLineHeightInTable = false;
    expect((await reopen(result)).adjustLineHeightInTable).toBe(false);
  });

  it("retains fractional-twip PICF dimensions but respects explicit resizing", async () => {
    const doc = story("");
    const width = twipToPx(7482 * 811 / 1000);
    const height = twipToPx(3487 * 839 / 1000);
    doc.paragraphs.head!.data.blocks[0].drawing = Object.assign(new Drawing(), {
      width, height, url: png, docPictureScale: { x: 811, y: 839 },
    });
    const result = await reopen(doc);
    const picture = result.paragraphs.head!.data.blocks[0].drawing!;
    expect(picture).toMatchObject({ width, height });
    picture.width = 200;
    expect((await reopen(result)).paragraphs.head!.data.blocks[0].drawing).toMatchObject({ width: 200, height });
  });

  it("preserves merged cells and large row properties in the Data stream", async () => {
    const doc = new Document();
    const p = paragraph("");
    const table = new Table();
    p.isTable = true;
    p.table = table;
    for (let col = 0; col < 25; col++) table.columns.push(Object.assign(new TableColumn(), { width: 30 }));
    for (let i = 0; i < 2; i++) {
      const row = new TableRow();
      for (let col = i; col < 25; col++) {
        const cell = new TableCell(story(i + "-" + col));
        cell.colIndex = col;
        cell.rowIndex = i;
        if (col === 0) cell.rowSpan = 2;
        if (i === 1 && col === 23) { cell.colSpan = 2; col++; }
        row.cells.push(cell);
      }
      table.rows.push(row);
    }
    doc.addParagraph(p);
    const result = await reopen(doc);
    const rows = result.paragraphs.head!.data.table!.rows;
    expect(rows[0].cells[0].rowSpan).toBe(2);
    expect(rows[1].cells.at(-1)?.colSpan).toBe(2);
    expect(rows[1].cells.at(-1)?.document.paragraphText()).toEqual(["1-23"]);
  });

  it("uses a valid final paragraph for a blank document and extends the DIFAT for large streams", () => {
    expect(new BinaryWord(new DocWriter().write(new Document())).text).toBe("\r");
    const data = new Uint8Array(8 * 1024 * 1024 + 21);
    data[data.length - 1] = 99;
    const file = new CompoundFile(writeCompound(new Uint8Array(), new Uint8Array(), data));
    expect(file.read("Data")?.at(-1)).toBe(99);
  });

  it("declines to silently discard unsupported objects", () => {
    const doc = story("text");
    doc.paragraphs.head!.data.blocks[0].drawing = new Drawing();
    expect(() => new DocWriter().write(doc)).toThrow(/DOCX/);
    const equation = story("x");
    equation.paragraphs.head!.data.blocks[0].mathXml = "<m:oMath/>";
    expect(() => new DocWriter().write(equation)).toThrow(/公式/);
  });
});
