import { describe, expect, it, vi } from "vitest";
import { PageLayoutCommand, dimensions, validPage } from "../../src/edit/PageLayoutCommand";
import { Document } from "../../src/model/document/Document";
import { Section } from "../../src/model/document/Section";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Block } from "../../src/model/block/Block";
import { DocReader } from "../../src/io/doc/DocReader";
import { DocWriter } from "../../src/io/doc/DocWriter";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { cmToPx, pxToTwip, twipToPx } from "../../src/shared/units";

function triple(): Document {
  const doc = new Document();
  for (let i = 0; i < 3; i++) {
    const section = new Section();
    section.pageWidthPx = twipToPx(11906);
    section.pageHeightPx = twipToPx(16838);
    section.leftMarginPx = twipToPx(1300 + i);
    doc.sections.push(section);
    const p = new Paragraph(i + 1);
    p.addBlock(Object.assign(new Block(), { text: String(i) }));
    p.sectionIndex = i;
    if (i < 2) p.attrs.endsSection = true;
    doc.addParagraph(p);
  }
  return doc;
}

describe("section page settings", () => {
  it("keeps a blank document sectionless on undo and ignores unchanged fields", () => {
    const doc = new Document();
    const reflow = vi.fn();
    expect(new PageLayoutCommand(doc, 0, { leftMarginPx: 96 }, reflow).applicable).toBe(false);
    const change = new PageLayoutCommand(doc, 0, { orientation: "landscape" }, reflow);
    change.do();
    expect(doc.sections[0].orientation).toBe("landscape");
    change.undo();
    expect(doc.sections).toHaveLength(0);
    change.do();
    expect(doc.sections).toHaveLength(1);
    expect(reflow).toHaveBeenCalledTimes(3);
  });

  it("retains unequal columns and rejects oversized gaps atomically", () => {
    const doc = triple();
    const custom = { count: 2, equalWidth: false, items: [{ widthPx: 120 }, { widthPx: 200 }] };
    doc.sections[0].columns = custom;
    doc.sections[1].pageWidthPx = 220;
    const columns = { count: 3, items: [], spacingPx: 48, equalWidth: true };
    const bad = new PageLayoutCommand(doc, "all", { columns }, vi.fn());
    expect(bad.invalidSection).toBe(1);
    bad.do();
    expect(doc.sections[0].columns).toBe(custom);
    const edit = new PageLayoutCommand(doc, 0, { columns }, vi.fn());
    edit.do();
    expect(doc.sections[0].columns?.count).toBe(3);
    edit.undo();
    expect(doc.sections[0].columns).toBe(custom);
    edit.do();
    new PageLayoutCommand(doc, 0, { columns: undefined }, vi.fn()).do();
    expect(doc.sections[0].columns).toBeUndefined();
  });

  it.each(["doc", "docx"])("rescales unequal columns per section and preserves gutters through %s", async format => {
    const doc = triple();
    doc.sections[1].pageWidthPx = 900;
    const columns = { count: 2, equalWidth: false, items: [{ widthPx: 100, spacingPx: 30 }, { widthPx: 200 }] };
    const edit = new PageLayoutCommand(doc, "all", { columns }, vi.fn());
    edit.do();
    const resize = new PageLayoutCommand(doc, 1, { rightMarginPx: 160 }, vi.fn());
    resize.do();
    const copy = format === "doc" ? (await new DocReader().read(new DocWriter().write(doc))).document
      : await new DocxReader().read(await new DocxWriter().write(doc));
    for (const s of copy.sections) {
      const [a, b] = s.columns!.items;
      expect(a.spacingPx).toBe(30);
      expect(Math.abs(pxToTwip(a.widthPx! * 2 - b.widthPx!))).toBeLessThanOrEqual(1);
      expect(pxToTwip(a.widthPx! + b.widthPx! + 30)).toBe(pxToTwip(s.pageWidthPx! - s.leftMarginPx! - (s.rightMarginPx ?? 96)));
    }
    resize.undo();
    edit.undo();
    expect(doc.sections.every(s => !s.columns)).toBe(true);
  });

  it.each(["doc", "docx"])("keeps signed character spacing and continuous sections through %s", async format => {
    const doc = triple();
    const middle = doc.sections[1];
    middle.breakType = "continuous";
    const edit = new PageLayoutCommand(doc, 1, { docGridType: "snapToChars", gridCharSpace: -2048, linePitchPx: 24 }, vi.fn());
    edit.do();
    expect(middle.gridCharSpace).toBe(-2048);
    edit.undo();
    expect(middle.docGridType).toBeUndefined();
    edit.do();
    const copy = format === "doc" ? (await new DocReader().read(new DocWriter().write(doc))).document
      : await new DocxReader().read(await new DocxWriter().write(doc));
    expect(copy.sections[1]).toMatchObject({ docGridType: "snapToChars", gridCharSpace: -2048, linePitchPx: 24, breakType: "continuous" });
    expect(copy.sections[0].gridCharSpace).toBeUndefined();
  });

  it("rejects the whole edit when one section has no usable body area", () => {
    const doc = triple();
    doc.sections[1].pageWidthPx = 220;
    const edit = new PageLayoutCommand(doc, "all", { gutterPx: 100 }, vi.fn());
    expect(edit.invalidSection).toBe(1);
    edit.do();
    expect(doc.sections.every(s => s.gutterPx === undefined)).toBe(true);
    expect(validPage({ ...dimensions(), headerFromEdgePx: NaN }, false)).toBe(false);
    expect(validPage({ ...dimensions(), gutterPx: 700 }, true)).toBe(true);
    expect(validPage({ ...dimensions(), gutterPx: 700 }, false)).toBe(false);
  });

  it("rotates different paper sizes independently without replacing section objects", () => {
    const doc = triple();
    const second = doc.sections[1];
    second.pageWidthPx = 600;
    second.pageHeightPx = 800;
    const edit = new PageLayoutCommand(doc, "all", { orientation: "landscape" }, vi.fn());
    edit.do();
    expect(second.pageWidthPx).toBe(800);
    expect(doc.sections[0].pageWidthPx).toBe(twipToPx(16838));
    edit.undo();
    expect(doc.sections[1]).toBe(second);
    expect(second.pageWidthPx).toBe(600);
    expect(second.orientation).toBeUndefined();
  });

  it.each(["doc", "docx"])("preserves untouched twips and section boundaries through %s", async format => {
    const doc = triple();
    doc.paragraphs.head!.data.addBlock(Object.assign(new Block(), { charType: "column" }));
    const edit = new PageLayoutCommand(doc, 1, {
      columns: { count: 3, items: [], spacingPx: twipToPx(456), equalWidth: true, separator: true },
      orientation: "landscape", headerFromEdgePx: cmToPx(1.5), footerFromEdgePx: cmToPx(1.6),
      rightMarginPx: cmToPx(2.85), gutterPx: cmToPx(.3),
    }, vi.fn());
    edit.do();
    new PageLayoutCommand(doc, "all", { topMarginPx: cmToPx(1.95) }, vi.fn()).do();
    const copy = format === "doc" ? (await new DocReader().read(new DocWriter().write(doc))).document
      : await new DocxReader().read(await new DocxWriter().write(doc));
    expect(copy.sections.map(s => pxToTwip(s.pageWidthPx!))).toEqual([11906, 16838, 11906]);
    expect(copy.sections.map(s => pxToTwip(s.leftMarginPx!))).toEqual([1300, 1301, 1302]);
    expect(copy.sections.map(s => pxToTwip(s.topMarginPx!))).toEqual([1106, 1106, 1106]);
    const middle = copy.sections[1];
    expect(copy.paragraphs.head!.data.blocks.some(b => b.charType === "column")).toBe(true);
    expect(middle.columns).toMatchObject({ count: 3, spacingPx: twipToPx(456), separator: true });
    expect(middle.orientation).toBe("landscape");
    expect([middle.headerFromEdgePx, middle.footerFromEdgePx, middle.rightMarginPx, middle.gutterPx]
      .map(value => pxToTwip(value!))).toEqual([850, 907, 1616, 170]);
  });
});
