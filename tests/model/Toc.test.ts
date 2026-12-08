import { describe, expect, it } from "vitest";
import { Block } from "../../src/model/block/Block";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Document } from "../../src/model/document/Document";
import { Line } from "../../src/model/line/Line";
import { assignTocPages, isTocStart, outlineLevelOf, syncToc, tocPageRight } from "../../src/model/toc/Toc";
import { DocxPackage } from "../../src/io/docx/ooxml/DocxPackage";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { StoryLayout } from "../../src/layout/StoryLayout";
import { FallbackMeasurer } from "../../src/layout/measure/FallbackMeasurer";
import { WordStreamBuilder } from "../../src/model/flatten/WordStreamBuilder";

function heading(document: Document, level: number, text: string): Paragraph {
  const paragraph = new Paragraph(document.nextParagraphId());
  paragraph.attrs.outlineLevel = level;
  const block = new Block();
  block.text = text;
  paragraph.addBlock(block);
  document.addParagraph(paragraph);
  return paragraph;
}

describe("目录", () => {
  it("按大纲级别生成条目，页码跟标题所在页", () => {
    const document = new Document();
    const first = heading(document, 1, "总则");
    heading(document, 2, "范围");
    const later = heading(document, 1, "管理要求");
    syncToc(document, first);

    const items = document.paragraphs.toArray();
    expect(items.map((item) => item.toc?.role)).toEqual(["start", "entry", "entry", "entry", "end", undefined, undefined, undefined]);
    expect(items[1].getFullText()).toBe("总则");
    expect(items[1].toc?.level).toBe(1);
    expect(items[2].getFullText()).toBe("范围");
    expect(items[2].attrs.leftChars).toBe(200);
    expect(items[3].getFullText()).toBe("管理要求");
    expect(items[0].getFullText()).toBe("目录");
    expect(first.bookmarks[0]).toMatch(/^_Toc/);

    const line = new Line();
    line.top = 900;
    later.lines = [line];
    assignTocPages(document, 800);
    expect(items[3].toc?.page).toBe(2);
    expect(items[3].toc?.targetId).toBe(later.id);
  });

  it("写出后再读回，条目连到标题，不把页码写进标题", async () => {
    const document = new Document();
    document.styles.add({ styleId: "Heading1", name: "heading 1", type: "paragraph" });
    const chapter = new Paragraph(document.nextParagraphId());
    chapter.attrs.styleId = "Heading1";
    chapter.attrs.outlineLevel = 1;
    const block = new Block();
    block.text = "第一章";
    chapter.addBlock(block);
    document.addParagraph(chapter);
    syncToc(document, chapter);
    const entry = document.paragraphs.toArray().find((item) => item.toc?.role === "entry");
    if (entry?.toc) {
      entry.toc.page = 4;
    }

    const read = await new DocxReader().read(await new DocxWriter().write(document));
    const items = read.paragraphs.toArray();
    const linked = items.find((item) => item.bookmarks.some((name) => name.startsWith("_Toc")));
    expect(items[0].toc?.role).toBe("start");
    expect(items[0].getFullText()).toBe("目录");
    expect(items[1].toc?.role).toBe("entry");
    expect(items[1].getFullText()).toBe("第一章");
    expect(items[1].toc?.targetId).toBe(linked?.id);
    expect(items[1].blocks.every((run) => run.field == null)).toBe(true);
    expect(linked?.attrs.outlineLevel).toBe(1);
    expect(linked?.getFullText()).toBe("第一章");
  });

  it("读入已有目录时识别标题级别，PAGEREF 不当成当前页码", () => {
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style>
</w:styles>`;
    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>目录</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="TOC1"/></w:pPr>
      <w:hyperlink w:anchor="_Toc10">
        <w:r><w:t>总则</w:t></w:r>
        <w:r><w:tab/></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> PAGEREF _Toc10 \\h </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>9</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:hyperlink>
    </w:p>
    <w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
    <w:p>
      <w:bookmarkStart w:id="10" w:name="_Toc10"/>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>总则</w:t></w:r>
      <w:bookmarkEnd w:id="10"/>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:r><w:t>范围</w:t></w:r>
    </w:p>
  </w:body>
</w:document>`;
    const document = new DocxReader().readPackage(DocxPackage.fromParts({ texts: { "word/styles.xml": styles, "word/document.xml": documentXml } }));
    const items = document.paragraphs.toArray();
    expect(items[0].toc?.role).toBe("start");
    expect(items[0].toc?.maxLevel).toBe(3);
    expect(items[1].toc?.role).toBe("entry");
    expect(items[1].getFullText()).toBe("总则");
    expect(items[1].blocks.every((run) => run.field == null)).toBe(true);
    expect(items[1].toc?.targetId).toBe(items[3].id);
    expect(items[2].toc?.role).toBe("end");
    expect(outlineLevelOf(items[3], document.styles)).toBe(1);
    expect(items[4].attrs.outlineLevel).toBe(2);
  });

  it("带页码制表位的目录条目对齐，目录中有部分书签缺失时整组保留已保存的页码", async () => {
    const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const styles = '<w:styles xmlns:w="' + ns + '"><w:style w:type="paragraph" w:styleId="TOC1">' +
      '<w:name w:val="toc 1"/><w:pPr><w:jc w:val="center"/><w:tabs>' +
      '<w:tab w:val="right" w:pos="3450" w:leader="dot"/></w:tabs></w:pPr></w:style></w:styles>';
    const entry = (title: string, bookmark: string, page: string) =>
      '<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:hyperlink w:anchor="' + bookmark + '">' +
      '<w:r><w:t>' + title + '</w:t></w:r><w:r><w:tab/></w:r>' +
      '<w:fldSimple w:instr="PAGEREF ' + bookmark + '"><w:r><w:t>' + page +
      '</w:t></w:r></w:fldSimple></w:hyperlink></w:p>';
    const documentXml = '<w:document xmlns:w="' + ns + '"><w:body><w:p>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>' +
      entry("短标题", "_TocMissing", "16") +
      entry("这是一条需要折行的测试目录标题用来验证起始位置与页码没有重叠", "_TocFound", "28") +
      '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' +
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:bookmarkStart w:id="1" w:name="_TocFound"/>' +
      '<w:r><w:t>有书签的目录目标</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p><w:sectPr/>' +
      '</w:body></w:document>';
    const reader = new DocxReader();
    const document = reader.readPackage(DocxPackage.fromParts({ texts: { "word/styles.xml": styles, "word/document.xml": documentXml } }));
    const entries = document.paragraphs.toArray().filter((paragraph) => paragraph.toc?.role === "entry");
    const constraints = { contentWidth: 240, contentHeight: 600, measurer: new FallbackMeasurer() };
    const layout = () => {
      new WordStreamBuilder().buildStoryOnly(document);
      return new StoryLayout().layout(document, constraints);
    };

    layout();
    expect(entries.map((paragraph) => paragraph.toc?.pageText)).toEqual(["16", "28"]);
    expect(entries[1].toc?.targetId).toBeGreaterThan(0);
    expect(entries[1].lines.length).toBeGreaterThan(1);
    for (const paragraph of entries) {
      expect(paragraph.attrs.textAlign).toBe("center");
      for (const line of paragraph.lines) {
        expect(line.startNode?.data.left).toBeCloseTo(line.leftBlankWidth);
        expect(line.leftBlankWidth + line.totalCharWidth).toBeLessThan(tocPageRight(paragraph, 240));
      }
    }

    const reopened = await reader.read(await new DocxWriter().write(document));
    const saved = reopened.paragraphs.toArray().filter((paragraph) => paragraph.toc?.role === "entry");
    expect(saved.map((paragraph) => paragraph.toc?.pageText)).toEqual(["16", "28"]);
    expect(saved[0].attrs.tabs).toEqual(entries[0].attrs.tabs);

    syncToc(document, null);
    layout();
    const refreshed = document.paragraphs.toArray().filter((paragraph) => paragraph.toc?.role === "entry");
    expect(refreshed.map((paragraph) => paragraph.toc?.pageText)).toEqual(["1"]);
  });

  it("TOC 域从首条开始时保留标题、条目样式和分节页码，保存后仍可更新", async () => {
    const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const styles = `<w:styles xmlns:w="${ns}">
      <w:style w:type="paragraph" w:styleId="TocTitle"><w:name w:val="TOC Heading"/></w:style>
      <w:style w:type="paragraph" w:styleId="level2"><w:name w:val="toc 2"/>
        <w:pPr><w:ind w:left="420"/></w:pPr>
      </w:style>
      <w:style w:type="character" w:styleId="Link"><w:name w:val="Hyperlink"/>
        <w:rPr><w:color w:val="0000FF"/><w:u w:val="single"/></w:rPr>
      </w:style>
    </w:styles>`;
    const documentXml = `<w:document xmlns:w="${ns}"><w:body>
      <w:p><w:pPr><w:pStyle w:val="TocTitle"/></w:pPr><w:r><w:t>目 录</w:t></w:r></w:p>
      <w:p>
        <w:pPr><w:pStyle w:val="level2"/><w:tabs><w:tab w:val="right" w:pos="9061" w:leader="dot"/></w:tabs>
          <w:ind w:firstLine="424" w:right="105"/>
        </w:pPr>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText>TOC \\o "1-2" \\h</w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:hyperlink w:anchor="_Toc1">
          <w:r><w:rPr><w:rStyle w:val="Link"/></w:rPr><w:t>1.1</w:t></w:r>
          <w:r><w:rPr><w:b/><w:color w:val="AA2200"/></w:rPr><w:t>编写目的</w:t></w:r>
          <w:r><w:tab/></w:r>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText>PAGEREF _Toc1 \\h</w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:t>9</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:hyperlink>
      </w:p>
      <w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
      <w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr>
        <w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t>编写目的</w:t></w:r><w:bookmarkEnd w:id="1"/>
      </w:p>
      <w:sectPr><w:pgNumType w:start="4" w:fmt="upperRoman"/></w:sectPr>
    </w:body></w:document>`;
    const reader = new DocxReader();
    const original = reader.readPackage(DocxPackage.fromParts({ texts: { "word/styles.xml": styles, "word/document.xml": documentXml } }));
    const [title, entry, end, chapter] = original.paragraphs.toArray();
    expect(title.getFullText()).toBe("目 录");
    expect(entry.toc).toMatchObject({ role: "entry", startsField: true, maxLevel: 2, level: 2, pageText: "9", targetId: chapter.id });
    expect(entry.getFullText()).toBe("1.1编写目的");
    expect(entry.blocks[0].link?.anchor).toBe("_Toc1");
    expect(entry.blocks[0].style.color).toBeUndefined();
    expect(entry.blocks[0].style.underline).toBeUndefined();
    expect(entry.blocks[1].style).toMatchObject({ bold: true, color: "#AA2200" });
    expect(entry.attrs.leftTwip).toBe(420);
    expect(entry.attrs.tabs?.[0]).toMatchObject({ val: "right", leader: "dot" });
    expect(tocPageRight(entry, 580)).toBe(578);
    expect(end.toc?.role).toBe("end");

    const onPage = (paragraph: Paragraph, pageIndex: number): Line => {
      const line = Object.assign(new Line(), { paragraph, pageIndex, top: pageIndex * 800 });
      paragraph.lines = [line];
      return line;
    };
    assignTocPages(original, 800, [onPage(title, 0), onPage(chapter, 1)]);
    expect(entry.toc).toMatchObject({ page: 4, pageText: "IV" });

    const reopened = await reader.read(await new DocxWriter().write(original));
    const saved = reopened.paragraphs.toArray();
    expect(saved.map((paragraph) => paragraph.toc?.role)).toEqual([undefined, "entry", "end", undefined]);
    expect(saved[1].toc).toMatchObject({ startsField: true, pageText: "IV", targetId: saved[3].id });
    expect(saved[1].getFullText()).toBe("1.1编写目的");
    expect(saved[1].attrs.tabs).toEqual(entry.attrs.tabs);
    syncToc(reopened, null);
    const updated = reopened.paragraphs.toArray();
    expect(updated.filter(isTocStart)).toEqual([updated[1]]);
    expect(updated[0].getFullText()).toBe("目 录");
    expect(updated[1].attrs.tabs).toEqual(entry.attrs.tabs);
    expect(updated[1].toc).toMatchObject({ role: "entry", startsField: true, targetId: updated[3].id });
  });
});
