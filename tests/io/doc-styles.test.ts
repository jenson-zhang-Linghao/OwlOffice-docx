import { describe, expect, it } from "vitest";
import { BinaryWord, readSprms } from "../../src/io/doc/BinaryWord";
import { DocReader } from "../../src/io/doc/DocReader";
import { paragraphProperties } from "../../src/io/doc/DocStyles";
import { DocWriter } from "../../src/io/doc/DocWriter";
import { Block } from "../../src/model/block/Block";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Document } from "../../src/model/document/Document";
import type { TabStop } from "../../src/model/style/ParagraphAttrs";

function add(doc: Document, styleId: string, text = "正文") {
  const p = new Paragraph(doc.nextParagraphId());
  p.attrs = { styleId };
  p.addBlock(Object.assign(new Block(), { text }));
  doc.addParagraph(p);
  return p;
}

async function reopen(doc: Document) {
  const result = await new DocReader().read(new DocWriter().write(doc));
  expect(result.warnings).toEqual([]);
  return result.document;
}

describe("Binary DOC styles and tab stops", () => {
  it("keeps late-defined parents, negative toggles and local character overrides", async () => {
    const doc = new Document();
    doc.styles.add({ styleId: "child", type: "paragraph", name: "说明", basedOn: "root",
      paragraphAttrs: { after: "160", textAlignment: "baseline" }, runStyle: { bold: false, italic: true } });
    doc.styles.add({ styleId: "root", type: "paragraph", name: "基础",
      paragraphAttrs: { leftTwip: 360, contextualSpacing: "1" }, runStyle: { bold: true, fontSizeHalfPoint: 28 } });
    doc.styles.add({ styleId: "note", type: "character", name: "提示", runStyle: { color: "#aa2200" } });
    const p = add(doc, "child");
    p.addBlock(Object.assign(new Block(), { text: "取消斜体", style: { characterStyleId: "note", italic: false } }));
    const result = await reopen(await reopen(doc));
    const paragraph = result.paragraphs.head!.data;
    const style = result.styles.get(paragraph.attrs.styleId!)!;
    expect(style.name).toBe("说明");
    expect(result.styles.get(style.basedOn!)?.name).toBe("基础");
    expect(paragraph.attrs).toMatchObject({ leftTwip: 360, after: "160", textAlignment: "baseline", contextualSpacing: "1" });
    expect(paragraph.blocks[0].style).toMatchObject({ bold: false, italic: true, fontSizeHalfPoint: 28 });
    const note = paragraph.blocks[1].style;
    expect(result.styles.get(note.characterStyleId!)?.name).toBe("提示");
    expect(note).toMatchObject({ bold: false, italic: false, color: "#aa2200" });
    const binary = new BinaryWord(new DocWriter().write(result));
    expect(binary.characterAt(0).properties.some(p => p.code === 0x0836)).toBe(false);
  });

  it("merges inherited stops, child deletions and direct overrides without changing the parent", async () => {
    const doc = new Document();
    doc.styles.add({ styleId: "base", type: "paragraph", paragraphAttrs: { tabs: [
      { val: "left", posPx: 48 }, { val: "center", posPx: 96 }, { val: "right", posPx: 384, leader: "dot" },
    ] } });
    doc.styles.add({ styleId: "child", type: "paragraph", basedOn: "base", paragraphAttrs: { tabs: [
      { val: "clear", posPx: 96 }, { val: "decimal", posPx: 240, leader: "hyphen" },
    ] } });
    const first = add(doc, "child", "目录\t12.5\t页");
    first.attrs.tabs = [{ val: "left", posPx: 48, leader: "underscore" }];
    add(doc, "base");
    const output = await reopen(await reopen(doc));
    const [child, parent] = output.paragraphs.toArray();
    expect(child.attrs.tabs).toEqual([
      { val: "left", posPx: 48, leader: "underscore" }, { val: "clear", posPx: 96 },
      { val: "decimal", posPx: 240, leader: "hyphen" }, { val: "right", posPx: 384, leader: "dot" },
    ]);
    expect(parent.attrs.tabs).toEqual(doc.styles.get("base")!.paragraphAttrs!.tabs);
  });

  it("decodes Word's range deletions and ignores truncated tabs without losing later properties", () => {
    const attrs = paragraphProperties(readSprms(Uint8Array.of(
      0x15, 0xc6, 9, 1, 0xd0, 2, 20, 0, 1, 0x20, 0x1c, 10,
      0x0d, 0xc6, 2, 0, 10, 0x06, 0x24, 1,
    )), [{ val: "left", posPx: 49 }]);
    expect(attrs.tabs).toContainEqual({ posPx: 49, val: "clear" });
    expect(attrs.tabs).toContainEqual({ posPx: 480, val: "right", leader: "dot" });
    expect(attrs.keepNext).toBe("1");
  });

  it("writes extended tab records and preserves subsequent paragraph properties", async () => {
    const doc = new Document();
    const p = add(doc, "Normal");
    const stops: TabStop[] = Array.from({ length: 64 }, (_, i) => ({ val: "clear", posPx: (i + 1) * 4 }));
    p.attrs.tabs = stops.concat(stops.map(tab => ({ posPx: tab.posPx + 260, val: "center", leader: "middleDot" })));
    p.attrs.textAlignment = "bottom";
    const result = (await reopen(doc)).paragraphs.head!.data;
    expect(result.attrs.tabs).toEqual(p.attrs.tabs);
    expect(result.attrs.textAlignment).toBe("bottom");
    p.attrs.tabs.push({ val: "right", posPx: 580 });
    expect(() => new DocWriter().write(doc)).toThrow(/制表位/);
  });

  it("resolves list indents between the style and direct properties without flattening them", async () => {
    const doc = new Document();
    doc.styles.add({ styleId: "detail", type: "paragraph",
      paragraphAttrs: { leftChars: 150, rightTwip: 120, firstLineTwip: 200, numId: "4", ilvl: "1" } });
    doc.numbering.setLevel("4", "1", {
      start: 1, numFmt: "bullet", lvlText: "■", leftTwip: 980, hangingTwip: 420,
    });
    add(doc, "detail").attrs.firstLineChars = 0;
    Object.assign(add(doc, "detail").attrs, { leftTwip: 0, firstLineTwip: 200, hangingTwip: 0 });
    add(doc, "detail").attrs.numId = "0";

    const imported = await reopen(doc);
    const binary = new BinaryWord(new DocWriter().write(imported));
    const direct = paragraphProperties(binary.paragraphAt(0).properties);
    expect(direct.leftTwip).toBeUndefined();
    expect(direct.hangingTwip).toBeUndefined();
    for (const result of [imported, await reopen(imported)]) {
      const [listed, custom, plain] = result.paragraphs.toArray();
      expect(listed.attrs).toMatchObject({ leftTwip: 980, firstLineTwip: 0, hangingTwip: 420, rightTwip: 120 });
      expect(listed.attrs.leftChars).toBeUndefined();
      expect(custom.attrs).toMatchObject({ leftTwip: 0, firstLineTwip: 200, hangingTwip: 0 });
      expect(plain.attrs).toMatchObject({ numId: "0", leftChars: 150, firstLineTwip: 200 });
    }
  });

  it("honors local twip overrides on a level defined in character units", async () => {
    const doc = new Document();
    doc.numbering.setLevel("3", "0", {
      start: 1, numFmt: "decimal", lvlText: "%1.", leftChars: 300, hangingChars: 150, rightChars: 100, rightTwip: 240,
    });
    Object.assign(add(doc, "Normal").attrs, { numId: "3", ilvl: "0" });
    Object.assign(add(doc, "Normal").attrs, { numId: "3", ilvl: "0", leftTwip: 0, firstLineTwip: 220 });
    Object.assign(add(doc, "Normal").attrs, { numId: "3", ilvl: "0", rightTwip: 240 });
    const [listed, custom, fallback] = (await reopen(await reopen(doc))).paragraphs.toArray();
    expect(fallback.attrs.rightTwip).toBe(240);
    expect(fallback.attrs.rightChars).toBeUndefined();
    expect(listed.attrs).toMatchObject({ leftChars: 300, hangingChars: 150, rightChars: 100 });
    expect(custom.attrs).toMatchObject({ leftTwip: 0, firstLineTwip: 220, rightChars: 100 });
    expect(custom.attrs.leftChars).toBeUndefined();
    expect(custom.attrs.hangingChars).toBeUndefined();
  });

  it("preserves line rule and list depth when only one part of a style property changes", async () => {
    const doc = new Document();
    for (const numId of ["1", "2"]) {
      doc.numbering.setLevel(numId, "2", { start: 1, numFmt: "decimal", lvlText: "%3." });
    }
    doc.styles.add({ styleId: "detail", type: "paragraph",
      paragraphAttrs: { line: "360", lineRule: "exact", numId: "1", ilvl: "2" } });
    const p = add(doc, "detail");
    Object.assign(p.attrs, { line: "400", lineRule: "exact", numId: "2", ilvl: "2" });
    const other = add(doc, "detail");
    Object.assign(other.attrs, { line: "360", lineRule: "atLeast", numId: "0", ilvl: "0" });
    const [one, two] = (await reopen(doc)).paragraphs.toArray();
    expect(one.attrs).toMatchObject({ line: "400", lineRule: "exact", ilvl: "2", numId: "2" });
    expect(two.attrs).toMatchObject({ line: "360", lineRule: "atLeast", ilvl: "0", numId: "0" });
  });
});
