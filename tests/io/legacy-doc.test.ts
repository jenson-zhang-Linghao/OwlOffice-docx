// @vitest-environment happy-dom
import { describe, expect, it } from "vitest";
import { DocReader } from "../../src/io/doc/DocReader";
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

    const exported = await new DocxWriter().write(document);
    expect(DocReader.matches(exported)).toBe(false);
    const reopened = await new DocxReader().read(exported);
    expect(reopened.paragraphText()).toEqual(document.paragraphText());
    expect(reopened.paragraphs.head?.data.blocks.every((block) => block.style.bold)).toBe(true);
    expect(reopened.characterSpacingControl).toBe("compressPunctuation");
    expect(reopened.paragraphs.head?.data.blocks[0].style.wHint).toBe("eastAsia");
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
