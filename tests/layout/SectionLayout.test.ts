import { describe, expect, it } from "vitest";
import { DocxPackage } from "../../src/io/docx/ooxml/DocxPackage";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { Drawing } from "../../src/model/inline/Drawing";
import { Block } from "../../src/model/block/Block";
import { WordStreamBuilder } from "../../src/model/flatten/WordStreamBuilder";
import { StoryLayout } from "../../src/layout/StoryLayout";
import { FallbackMeasurer } from "../../src/layout/measure/FallbackMeasurer";
import { PageSetup } from "../../src/render/page/PageSetup";
import { pageOrigins, visiblePageRange } from "../../src/ui/workspace/WorkspaceLayout";

function section(type: string, wide = false, extra = "") {
  return `<w:sectPr><w:type w:val="${type}"/>
    <w:pgSz w:w="${wide ? 9000 : 6000}" w:h="${wide ? 6000 : 9000}" w:orient="${wide ? "landscape" : "portrait"}"/>
    <w:pgMar w:left="600" w:right="900" w:top="600" w:bottom="600"/>${extra}</w:sectPr>`;
}
function paragraph(text: string, end = "") {
  return `<w:p><w:pPr>${end}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
}
function read(xml: string) {
  const doc = new DocxReader().readPackage(DocxPackage.fromParts({ texts: {
    "word/document.xml": `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${xml}</w:body></w:document>`,
  } }));
  new WordStreamBuilder().build(doc);
  return doc;
}
function layout(doc: ReturnType<typeof read>) {
  const pageSetup = new PageSetup({ width: 400, height: 600, leftMargin: 40, rightMargin: 60, headerHeight: 40, footerHeight: 40 });
  const constraints = { contentWidth: 300, contentHeight: 520, measurer: new FallbackMeasurer(), pageSetup };
  const lines = new StoryLayout().layout(doc, constraints);
  return { lines, pageSetup, constraints };
}

describe("逐节排版", () => {
  it("单栏标题、双栏正文、单栏结语共用纸页，栏线只覆盖正文", () => {
    const cols = '<w:cols w:num="2" w:space="300" w:sep="1"/>';
    const doc = read(paragraph("标题", section("nextPage")) + paragraph("一") + paragraph("二") +
      paragraph("三") + paragraph("四", section("continuous", false, cols)) + paragraph("结语") + section("continuous"));
    const { lines, pageSetup } = layout(doc);
    expect(pageSetup.pages).toHaveLength(1);
    expect(lines.map(l => l.pageIndex)).toEqual([0,0,0,0,0,0]);
    expect(lines[1].top).toBeCloseTo(lines[0].height);
    expect(lines[3].top).toBeCloseTo(lines[1].top);
    expect(lines[3].leftBlankWidth).toBe(160);
    expect(lines[5].top).toBeCloseTo(lines[4].top + lines[4].height);
    expect(pageSetup.at(0).columnBands?.[0].top).toBeCloseTo(lines[1].top);
    expect(pageSetup.at(0).columnBands?.[0].bottom).toBeCloseTo(lines[5].top);
  });

  it("变栏只使用首页剩余高度，跨页后恢复整页高度", () => {
    const cols = '<w:cols w:num="2" w:space="300"/>';
    const doc = read(paragraph("标题", section("nextPage")) + paragraph("正文").repeat(100) + section("continuous", false, cols));
    const { lines, pageSetup } = layout(doc);
    const firstOnNextPage = lines.find(l => l.pageIndex === 1)!;
    expect(firstOnNextPage.top).toBeCloseTo(pageSetup.storyStart(1));
    for (const line of lines) {
      const top = line.top - pageSetup.storyStart(line.pageIndex!);
      expect(top + line.height).toBeLessThanOrEqual(520.001);
      if (line.pageIndex === 0 && line !== lines[0]) expect(top).toBeGreaterThanOrEqual(lines[0].height - .001);
    }
  });

  it("同页切换字符网格，增量重排与首次排版一致，段落可取消对齐", () => {
    const grid = '<w:docGrid w:type="linesAndChars" w:linePitch="450" w:charSpace="6144"/>';
    const doc = read(paragraph("字符", section("nextPage")) + paragraph("字符", '<w:spacing w:line="240" w:lineRule="auto"/>') +
      paragraph("字符", '<w:snapToGrid w:val="0"/>') + section("continuous", false, grid));
    const { lines, pageSetup, constraints } = layout(doc);
    expect(pageSetup.pages).toHaveLength(1);
    expect(lines[1].boxHeight).toBeCloseTo(30);
    expect(lines[1].getWord(0)!.width).toBeCloseTo(lines[0].getWord(0)!.width + 2);
    expect(lines[2].getWord(0)!.width).toBeCloseTo(lines[0].getWord(0)!.width);
    const prior = lines[1].totalCharWidth;
    const next = new StoryLayout().reflow(doc, constraints, [lines[1].paragraph!], lines, lines[1].startNode!);
    expect(next[1].totalCharWidth).toBeCloseTo(prior);
  });

  it.each([90, 190])("按不等宽栏断行，左栏 %i 像素，跨页后重新从左栏开始", left => {
    const cols = `<w:cols w:equalWidth="0" w:sep="1"><w:col w:w="${left*15}" w:space="300"/><w:col w:w="${(280-left)*15}"/></w:cols>`;
    const doc = read(paragraph("文".repeat(1600)) + section("nextPage", false, cols));
    const { lines, pageSetup } = layout(doc);
    expect(pageSetup.at(0).columnRules).toEqual([left + 10]);
    const first = lines.filter(l => l.pageIndex === 0);
    const right = first.find(l => l.leftBlankWidth > 0)!;
    expect(right.leftBlankWidth).toBe(left + 20);
    expect(right.contentWidth).toBe(300);
    expect(first[0].contentWidth).toBe(left);
    expect(right.length > first[0].length).toBe(left < 140);
    expect(lines.find(l => l.pageIndex === 1)!.leftBlankWidth).toBe(0);
    expect(lines.reduce((sum, l) => sum + l.length, 0)).toBe(1601);
    for (const line of lines) {
      const end = line.getLastNode()!.data;
      expect(end.left + end.kernedWidth).toBeLessThanOrEqual((line.leftBlankWidth ? 300 : left) + .01);
    }
  });

  it("三栏的独立间距和分栏符共同决定分隔线和文字位置", () => {
    const cols = '<w:cols w:equalWidth="0" w:sep="1"><w:col w:w="900" w:space="150"/><w:col w:w="1350" w:space="300"/><w:col w:w="1800"/></w:cols>';
    const xml = '<w:p>' + ['A','B','C'].map(c => `<w:r><w:t>${c}</w:t></w:r>`).join('<w:r><w:br w:type="column"/></w:r>') + '</w:p>';
    const { lines, pageSetup } = layout(read(xml + section("nextPage", false, cols)));
    expect(pageSetup.at(0).columnRules).toEqual([65,170]);
    expect(lines.filter(l => !l.type).map(l => [l.leftBlankWidth, l.contentWidth])).toEqual([[0,60],[70,160],[180,300]]);
  });

  it("短文末页均衡分栏，奇数行左栏多一行", () => {
    const doc = read(paragraph("A").repeat(9) + section("nextPage", false, '<w:cols w:num="2" w:space="300"/>'));
    const { lines, pageSetup } = layout(doc);
    expect(pageSetup.pages).toHaveLength(1);
    expect(lines.map(l => l.leftBlankWidth)).toEqual([0,0,0,0,0,160,160,160,160]);
    expect(lines[5].top).toBeCloseTo(0);
  });

  it("等宽分栏先换栏再换页，编辑重排保留右栏位置", () => {
    const doc = read(paragraph("文".repeat(1200)) + section("nextPage", false, '<w:cols w:num="2" w:space="300" w:sep="1"/>'));
    const { lines, pageSetup, constraints } = layout(doc);
    expect(pageSetup.at(0).columnRules).toEqual([150]);
    expect(lines[0].contentWidth).toBe(140);
    const second = lines.find(l => l.leftBlankWidth === 160)!;
    expect(second.pageIndex).toBe(0);
    expect(second.top).toBeCloseTo(0);
    expect(second.startNode!.data.left).toBeCloseTo(160);
    expect(lines.find(l => l.pageIndex === 1)!.top).toBeCloseTo(520);
    const updated = new StoryLayout().reflow(doc, constraints, [second.paragraph!], lines, second.startNode!);
    expect(updated.map(l => [l.top, l.leftBlankWidth, l.pageIndex])).toEqual(lines.map(l => [l.top, l.leftBlankWidth, l.pageIndex]));
  });

  it("分栏符进入右栏，分页符和段前分页跳过剩余栏", () => {
    const doc = read('<w:p><w:r><w:t>A</w:t></w:r><w:r><w:br w:type="column"/></w:r><w:r><w:t>B</w:t></w:r></w:p>' +
      paragraph("C", "<w:pageBreakBefore/>") +
      '<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>D</w:t></w:r></w:p>' +
      section("nextPage", false, '<w:cols w:num="2" w:space="300"/>'));
    const { lines } = layout(doc);
    expect(lines.filter(l => !l.type).map(l => [l.pageIndex, l.leftBlankWidth])).toEqual([[0,0],[0,160],[1,0],[2,0]]);
  });

  it.each([["continuous", 1], ["nextPage", 2], ["evenPage", 2], ["oddPage", 3]] as const)(
    "新节类型 %s 决定第二节起始页", (type, page) => {
      const doc = read(paragraph("A", section("nextPage")) + paragraph("B") + section(type));
      const { lines } = layout(doc);
      expect(doc.paragraphs.head!.data.sectionBreak).toBe(type);
      expect(lines[1].top).toBe(page === 1 ? lines[0].height : (page - 1) * 520);
    });
  it("横向宽表按本节版心计算，后续纵向页面按实际高度堆叠", () => {
    const table = `<w:tbl><w:tblPr><w:tblW w:type="pct" w:w="5000"/></w:tblPr><w:tblGrid><w:gridCol w:w="7500"/></w:tblGrid>
      <w:tr><w:tc>${paragraph("表")}</w:tc></w:tr></w:tbl>`;
    const doc = read(paragraph("A", section("nextPage")) + table + paragraph("B", section("nextPage", true)) + paragraph("C") + section("nextPage"));
    const { pageSetup, lines, constraints } = layout(doc);
    expect(doc.paragraphs.toArray()[1].table!.columnWidths).toEqual([500]);
    expect(lines.map(line => line.pageIndex)).toEqual([0, 1, 1, 2]);
    expect(lines.at(-1)!.top).toBe(840);
    expect(pageOrigins(pageSetup, 3, 10)).toEqual([{x:110,y:32},{x:10,y:656},{x:110,y:1080}]);
    expect(visiblePageRange(pageSetup, 3, 1079, 1085)).toEqual({start:2,end:3});
    const again = new StoryLayout().reflow(doc, constraints, [doc.paragraphs.tail!.data], lines);
    expect(again.map(l => l.top)).toEqual(lines.map(l => l.top));
  });
  it("偶数页分节在已有两页的正文后补空白页，下一节重启页码不影响纸张顺序", () => {
    const doc = read(paragraph("A", section("nextPage")) + paragraph("B", section("nextPage", true)) +
      paragraph("C") + section("evenPage", false, '<w:pgNumType w:start="1"/>'));
    const { lines, pageSetup } = layout(doc);
    expect(lines.map(l => l.pageIndex)).toEqual([0, 1, 3]);
    expect(pageSetup.pages.map(p => p.blank)).toEqual([false, false, true, false]);
    expect(pageSetup.at(2).width).toBe(600);
    expect(lines[2].top).toBe(1160);
  });

  it("同纸型连续节不强制分页，切换纸型时重新排版", () => {
    const doc = read(paragraph("A", section("nextPage")) + paragraph("B", section("continuous")) +
      paragraph("C") + section("continuous", true));
    const { lines, pageSetup } = layout(doc);
    expect(lines.map(l => l.pageIndex)).toEqual([0, 0, 1]);
    expect(pageSetup.at(1).width).toBe(600);
  });

  it("镜像边距和不同页眉占高逐页应用，表格按每页实际剩余空间拆行", () => {
    const row = `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="2250" w:hRule="exact"/></w:trPr><w:tc>${paragraph("表")}</w:tc></w:tr>`;
    const doc = read(`<w:tbl><w:tblGrid><w:gridCol w:w="4500"/></w:tblGrid>${row.repeat(7)}</w:tbl>` + section("nextPage"));
    doc.mirrorMargins = true;
    const { constraints, pageSetup } = layout(doc);
    pageSetup.bandExtent = (_, page) => ({header: page === 1 ? 150 : 0, footer: 0});
    const lines = new StoryLayout().layout(doc, constraints);
    expect(pageSetup.pages.map(p => p.setup.leftMargin)).toEqual([40, 60, 40]);
    expect(pageSetup.pages.map(p => p.setup.contentHeight)).toEqual([362, 520, 520]);
    expect(lines.map(l => [l.tableRowFrom, l.tableRowTo])).toEqual([[0, 2], [2, 5], [5, 7]]);
    expect(lines.map(l => l.top)).toEqual([0, 362, 882]);
  });

  it.each(["continuous", "nextPage"])("有环绕图片时仅独立节复用行坐标 %s", (type) => {
    const doc = read(paragraph("图", section("nextPage")) + paragraph("后文") + section(type));
    const block = new Block();
    block.drawing = Object.assign(new Drawing(), {
      position: "anchor", width: 60, height: 80,
      anchorSet: { topFrom: "paragraph", leftFrom: "column", wrapType: "square" },
    });
    doc.paragraphs.head!.data.addBlock(block);
    new WordStreamBuilder().build(doc);
    const { lines, constraints } = layout(doc);
    const last = doc.paragraphs.tail!.data;
    const point = last.lines[0].startNode!;
    point.data.char = "另";
    point.data.intChar = "另".charCodeAt(0);
    const updated = new StoryLayout().reflow(doc, constraints, [last], lines, point);
    expect(updated === lines).toBe(type === "nextPage");
    expect(doc.anchors[0].pageIndex).toBe(0);
    const fresh = new StoryLayout().layout(doc, constraints);
    const positions = (items: typeof lines) => items.map(l => [l.pageIndex, l.top, l.leftBlankWidth, l.length]);
    expect(positions(updated)).toEqual(positions(fresh));
  });

  it("另存保留方向、分栏、字符网格和换栏节", async () => {
    const extra = '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="2100" w:space="300"/><w:col w:w="5100"/></w:cols><w:docGrid w:type="linesAndChars" w:charSpace="4096"/>';
    const doc = read(paragraph("A", section("nextPage")) + paragraph("B") + section("nextColumn", true, extra));
    const xml = (await DocxPackage.open(await new DocxWriter().write(doc))).xml("word/document.xml")!;
    for (const attr of ['w:orient="landscape"', 'w:num="2"', 'w:w="2100"', 'w:charSpace="4096"', 'w:val="nextColumn"']) expect(xml).toContain(attr);
  });
});
