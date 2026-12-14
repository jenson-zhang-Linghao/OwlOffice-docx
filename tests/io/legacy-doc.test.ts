// @vitest-environment happy-dom
import { describe, expect, it } from "vitest";
import { DOC_TABLE } from "../../src/io/doc/BinaryWord";
import { readFloatingPictures } from "../../src/io/doc/DocPictures";
import { paragraphProperties } from "../../src/io/doc/DocStyles";
import { Document } from "../../src/model/document/Document";
import { DocReader, readDocSettings } from "../../src/io/doc/DocReader";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { legacyDocFixture } from "../fixtures/legacy-doc";

describe("Word binary import", () => {
  it("reads mixed text pieces in document order and preserves formatting and breaks in DOCX", async () => {
    const data = legacyDocFixture();
    expect(DocReader.matches(data)).toBe(true);
    const { document, warnings } = await new DocReader().read(data);
    expect(warnings).toEqual([]);
    expect(document.paragraphText()).toEqual(["Hi\t江西\n正文"]);
    expect(document.paragraphs.head?.data.blocks.every((block) => block.style.bold)).toBe(true);
    expect(document.characterSpacingControl).toBe("compressPunctuation");
    expect(document.paragraphs.head?.data.blocks[0].style.wHint).toBe("eastAsia");

    const typography = { characterSpacingTwip: -10, characterScale: 90, kerningHalfPoint: 24 };
    expect(document.paragraphs.head?.data.blocks[0].style).toMatchObject(typography);
    const exported = await new DocxWriter().write(document);
    expect(DocReader.matches(exported)).toBe(false);
    const reopened = await new DocxReader().read(exported);
    expect(reopened.paragraphText()).toEqual(document.paragraphText());
    expect(reopened.paragraphs.head?.data.blocks.every((block) => block.style.bold)).toBe(true);
    expect(reopened.paragraphs.head?.data.blocks[0].style).toMatchObject(typography);
    expect(reopened.characterSpacingControl).toBe("compressPunctuation");
    expect(reopened.paragraphs.head?.data.blocks[0].style.wHint).toBe("eastAsia");
  });

  it("reads the inverted table grid flag only when Dop2000 is present", () => {
    const doc = new Document();
    const bytes = new Uint8Array(544);
    readDocSettings(new DataView(bytes.buffer, 0, 500), doc);
    expect(doc.adjustLineHeightInTable).toBe(false);
    readDocSettings(new DataView(bytes.buffer), doc);
    expect(doc.adjustLineHeightInTable).toBe(true);
    bytes[512] = 0x08;
    readDocSettings(new DataView(bytes.buffer), doc);
    expect(doc.adjustLineHeightInTable).toBe(false);
  });

  it.each([0, 1])("reads the DOC grid and Latin wrapping flags directly (%i)", value => {
    const operand = new DataView(Uint8Array.of(value).buffer);
    expect(paragraphProperties([{ code: 0x2447, operand }, { code: 0x2434, operand }]))
      .toMatchObject({ snapToGrid: String(value), wordWrap: String(value) });
  });

  it("rejects encrypted documents and cyclic chains", async () => {
    const encrypted = legacyDocFixture();
    new DataView(encrypted).setUint16(5 * 512 + 10, 0x100, true);
    await expect(new DocReader().read(encrypted)).rejects.toThrow("暂不支持打开加密的 .doc 文件");

    const malformed = legacyDocFixture();
    new DataView(malformed).setUint32(512 + 4 * 4, 4, true);
    await expect(new DocReader().read(malformed)).rejects.toThrow("OLE 扇区链无效或存在循环");
  });
});

describe("DOC 浮动图片", () => {
  function concat(...parts: Uint8Array[]) {
    const result = new Uint8Array(parts.reduce((n, part) => n + part.length, 0));
    let at = 0;
    for (const part of parts) {
      result.set(part, at);
      at += part.length;
    }
    return result;
  }

  function record(type: number, instance: number, data: Uint8Array) {
    const header = new Uint8Array(8);
    const view = new DataView(header.buffer);
    view.setUint16(0, instance << 4, true);
    view.setUint16(2, type, true);
    view.setUint32(4, data.length, true);
    return concat(header, data);
  }

  it("通过正文位置、形状 ID 和图片库索引定位图片，缺少图片数据时跳过", async () => {
    const positions = new Uint8Array(34);
    const view = new DataView(positions.buffer);
    [1, 3, 71, -30, 45, 1470, 795].forEach((value, i) => view.setInt32(i * 4, value, true));
    view.setUint16(28, (2 << 1) | (2 << 3) | (2 << 5) | (3 << 9), true);
    const fbse = new Uint8Array(36);
    new DataView(fbse.buffer).setUint32(28, 12, true);
    const store = record(0xf000, 0, record(0xf001, 1, record(0xf007, 6, fbse)));
    const id = record(0xf00a, 75, Uint8Array.of(71, 0, 0, 0, 0, 0, 0, 0));
    const picture = record(0xf00b, 1, Uint8Array.of(4, 0x41, 1, 0, 0, 0));
    const shapes = record(0xf002, 0, record(0xf003, 0, record(0xf004, 0, concat(id, picture))));
    const stream = concat(store, Uint8Array.of(0), shapes);
    const image = Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10);
    const word = concat(new Uint8Array(12), record(0xf01e, 0x6e0, concat(new Uint8Array(17), image)));
    const source = { word, bodyLength: 3, text: "甲\x08乙", table: (i: number) => i === DOC_TABLE.bodyShapes ? positions : stream };
    const pictures = await readFloatingPictures(source);
    expect(pictures.get(1)).toMatchObject({
      width: 100, height: 50, position: "anchor", sourceUrl: "data:image/png;base64,iVBORw0KGgo=",
      anchorSet: { left: -2, top: 3, leftFrom: "column", topFrom: "paragraph", wrapType: "square", wrapSide: "largest" },
    });
    expect((await readFloatingPictures({ ...source, word: word.slice(0, 14) })).size).toBe(0);
    view.setUint32(8, 72, true);
    expect((await readFloatingPictures(source)).size).toBe(0);
  });
});
