import { describe, expect, it } from "vitest";
import { paragraphProperties } from "../../src/io/doc/DocStyles";
import { DocTable } from "../../src/io/doc/DocTables";
import { DocxPackage } from "../../src/io/docx/ooxml/DocxPackage";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { SettingsParser } from "../../src/io/docx/reader/SettingsParser";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { FallbackMeasurer } from "../../src/layout/measure/FallbackMeasurer";
import { StoryLayout } from "../../src/layout/StoryLayout";
import { Document } from "../../src/model/document/Document";
import { Paragraph } from "../../src/model/block/Paragraph";
import { WordStreamBuilder } from "../../src/model/flatten/WordStreamBuilder";

const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const relations = "http://schemas.openxmlformats.org/package/2006/relationships";
const reader = new DocxReader();

describe("DOCX 排版审计", () => {
  it("保留段落结束标记样式并合并封面末尾重复的分页", async () => {
    const pack = DocxPackage.fromParts({ texts: {
      "word/document.xml": `<w:document xmlns:w="${word}"><w:body>
        <w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr>
          <w:sdtContent>
            <w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>Cover</w:t></w:r></w:p>
            <w:p><w:r><w:br w:type="page"/></w:r></w:p>
          </w:sdtContent>
        </w:sdt>
        <w:p><w:pPr><w:sectPr/></w:pPr></w:p>
        <w:p><w:r><w:br w:type="page"/><w:t>Body</w:t></w:r></w:p>
      </w:body></w:document>`,
      "word/settings.xml": `<w:settings xmlns:w="${word}"><w:compat><w:balanceSingleByteDoubleByteWidth/></w:compat></w:settings>`,
    } });
    const document = await reader.read(await pack.generate());
    const reopened = await reader.read(await new DocxWriter().write(document));
    for (const model of [document, reopened]) {
      expect(model.balanceSpaceWidth).toBe(true);
      expect(model.paragraphText()).toEqual(["Cover", "", "Body"]);
      const paragraph = model.paragraphs.head!.data;
      expect(paragraph.blocks[0].style.bold).not.toBe(true);
      expect(paragraph.paragraphMarkStyle?.bold).toBe(true);
      expect(model.paragraphs.tail!.data.blocks[0].charType).toBe("page");
    }
  });

  it("按 OPC 根关系找到非默认正文、样式、设置和页眉媒体", async () => {
    const main = `<w:document xmlns:w="${word}" xmlns:r="${office}"><w:body>
      <w:p><w:pPr><w:pStyle w:val="Large"/></w:pPr><w:r><w:t>换路径</w:t></w:r></w:p>
      <w:sectPr><w:headerReference r:id="h" w:type="default"/></w:sectPr>
    </w:body></w:document>`;
    const header = `<w:hdr xmlns:w="${word}" xmlns:r="${office}" xmlns:v="urn:schemas-microsoft-com:vml">
      <w:p><w:r><w:pict><v:shape style="width:18pt;height:12pt"><v:imagedata r:id="i"/></v:shape></w:pict></w:r></w:p>
    </w:hdr>`;
    const pack = DocxPackage.fromParts({
      texts: {
        "_rels/.rels": `<Relationships xmlns="${relations}"><Relationship Id="m" Type="${office}/officeDocument" Target="content/main.xml"/></Relationships>`,
        "content/_rels/main.xml.rels": `<Relationships xmlns="${relations}">
          <Relationship Id="s" Type="${office}/styles" Target="styles-main.xml"/>
          <Relationship Id="x" Type="${office}/settings" Target="/configuration/presets.xml"/>
          <Relationship Id="h" Type="${office}/header" Target="../bands/one.xml"/>
        </Relationships>`,
        "content/main.xml": main,
        "content/styles-main.xml": `<w:styles xmlns:w="${word}"><w:style w:type="paragraph" w:styleId="Large"><w:rPr><w:sz w:val="40"/></w:rPr></w:style></w:styles>`,
        "configuration/presets.xml": `<w:settings xmlns:w="${word}"><w:defaultTabStop w:val="960"/></w:settings>`,
        "bands/one.xml": header,
        "bands/_rels/one.xml.rels": `<Relationships xmlns="${relations}"><Relationship Id="i" Type="${office}/image" Target="../pictures/logo.png"/></Relationships>`,
      },
      media: { "pictures/logo.png": "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aCf0AAAAASUVORK5CYII=" },
    });
    const document = await reader.read(await pack.generate());
    expect(document.partName).toBe("content/main.xml");
    expect(document.paragraphText()).toEqual(["换路径"]);
    expect(document.paragraphs.head!.data.blocks[0].style.fontSizeHalfPoint).toBe(40);
    expect(document.defaultTabStopTwip).toBe(960);
    expect(document.header()?.paragraphs.head?.data.blocks[0].drawing).toMatchObject({ width: 24, height: 16 });
  });

  it("按规范位置写出表格网格兼容开关，并能回读历史文件", async () => {
    const document = new Document();
    document.adjustLineHeightInTable = true;
    const saved = await new DocxWriter().write(document);
    const xml = (await DocxPackage.open(saved)).xml("word/settings.xml")!;
    expect(xml).toContain("<w:compat><w:adjustLineHeightInTable/></w:compat>");
    expect((await reader.read(saved)).adjustLineHeightInTable).toBe(true);
    const parser = new SettingsParser();
    expect(parser.parse(`<w:settings xmlns:w="${word}"><w:adjustLineHeightInTable/></w:settings>`).adjustLineHeightInTable).toBe(true);
    expect(parser.parse(`<w:settings xmlns:w="${word}"><w:adjustLineHeightInTable/><w:compat><w:adjustLineHeightInTable w:val="0"/></w:compat></w:settings>`).adjustLineHeightInTable).toBe(false);
  });

  it("保留同一文字段内的文本、制表、软回车、连字符和分页顺序", async () => {
    const document = reader.readPackage(DocxPackage.fromParts({ texts: {
      "word/document.xml": `<w:document xmlns:w="${word}"><w:body><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t><w:tab/><w:t>B</w:t><w:cr/><w:t>C</w:t><w:noBreakHyphen/><w:t>D</w:t><w:softHyphen/><w:t>E</w:t><w:lastRenderedPageBreak/><w:br w:type="page"/><w:t>F</w:t></w:r></w:p></w:body></w:document>`,
    } }));
    const reopened = await reader.read(await new DocxWriter().write(document));
    for (const model of [document, reopened]) {
      const blocks = model.paragraphs.toArray().flatMap((paragraph) => paragraph.blocks);
      expect(blocks.map((block) => block.text ?? "").join("")).toBe("A\tB\nC\u2011D\u00adEF");
      expect(blocks.filter((block) => block.charType === "page")).toHaveLength(1);
      expect(blocks.filter((block) => block.text).every((block) => block.style.bold)).toBe(true);
    }
  });

  it("旧 DOC 的字符缩进只换算一次，另存保留显式左对齐和孤行控制", async () => {
    const sprm = (code: number, value: number) => {
      const operand = new DataView(new ArrayBuffer(2));
      operand.setInt16(0, value, true);
      return { code, operand };
    };
    const doc = new Document();
    const p = new Paragraph(1);
    p.attrs = { ...paragraphProperties([sprm(0x4457, 200), sprm(0x4455, 20)]),
      textAlign: "left", widowControl: "1", snapToGrid: "1" };
    doc.addParagraph(p);
    expect(p.attrs).toMatchObject({ firstLineChars: 200, rightChars: 20 });
    expect(paragraphProperties([sprm(0x4457, -150), sprm(0x4456, 80)])).toMatchObject({ hangingChars: 150, leftChars: 80 });
    const bytes = await new DocxWriter().write(doc);
    const xml = (await DocxPackage.open(bytes)).xml("word/document.xml")!;
    expect(xml).toContain('<w:jc w:val="left"/>');
    expect(xml).toContain('<w:widowControl w:val="1"/>');
    expect((await reader.read(bytes)).paragraphs.head!.data.attrs).toMatchObject({ firstLineChars: 200, rightChars: 20 });
  });

  it.each([0x5400, 0x548a])("旧 DOC 导入后保留居中宽表，对齐属性 %i", async (code) => {
    const doc = new Document();
    const table = new DocTable(doc, new Paragraph(1));
    table.endCell();
    table.endCell();
    const layout = new DataView(new ArrayBuffer(7));
    layout.setUint8(0, 2);
    layout.setInt16(3, 4800, true);
    layout.setInt16(5, 9600, true);
    const alignment = new DataView(new ArrayBuffer(2));
    alignment.setUint16(0, 1, true);
    table.endRow([{ code: 0xd608, operand: layout }, { code, operand: alignment }]);
    table.finish();

    const reopened = await reader.read(await new DocxWriter().write(doc));
    for (const model of [doc, reopened]) {
      new WordStreamBuilder().buildStoryOnly(model);
      new StoryLayout().layout(model, {
        contentWidth: 500, contentHeight: 900, leftMargin: 100, pageWidth: 700, measurer: new FallbackMeasurer(),
      });
      const parsed = model.paragraphs.head!.data.table!;
      expect(parsed.cellMargin).toEqual({ top: 0, bottom: 0, left: 7.2, right: 7.2 });
      expect(parsed.rows[0].cells[0].document.fitDocxCellPunctuation).toBe(true);
      expect(parsed.align).toBe("center");
      expect(parsed.columnWidths).toEqual([320, 320]);
    }
  });
});

function readBody(body: string, extra: Record<string, string> = {}, attributes = ""): Document {
  return reader.readPackage(DocxPackage.fromParts({ texts: {
    "word/document.xml": `<w:document xmlns:w="${word}" ${attributes}><w:body>${body}</w:body></w:document>`,
    ...extra,
  } }));
}

describe("DOCX 文件与度量", () => {
  it("正文网格按段落所在节取用，固定行距和关闭贴齐的段落保留原有高度", () => {
    const doc = readBody(`
      <w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:sz w:val="26"/></w:rPr><w:t>One</w:t></w:r></w:p>
      <w:p><w:pPr><w:sectPr><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr></w:pPr></w:p>
      <w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:t>Two</w:t></w:r></w:p>
      <w:p><w:pPr><w:snapToGrid w:val="0"/></w:pPr><w:r><w:t>Opt out</w:t></w:r></w:p>
      <w:p><w:pPr><w:spacing w:lineRule="exact" w:line="180"/></w:pPr><w:r><w:t>Exact</w:t></w:r></w:p>
      <w:p><w:pPr><w:sectPr><w:docGrid w:type="lines" w:linePitch="500"/></w:sectPr></w:pPr></w:p>
      <w:p><w:r><w:t>Three</w:t></w:r></w:p>
      <w:tbl><w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
      <w:sectPr><w:docGrid w:linePitch="312"/></w:sectPr>
    `);
    const layout = new StoryLayout();
    const constraints = { contentWidth: 400, contentHeight: 800, linePitchPx: 20.8, measurer: new FallbackMeasurer() };
    new WordStreamBuilder().buildStoryOnly(doc);
    const lines = layout.layout(doc, constraints);
    const [one, , two, optOut, exact, , three] = doc.paragraphs.toArray();
    expect(one.lines[0].boxHeight).toBeCloseTo(41.6);
    expect(two.lines[0].boxHeight).toBeCloseTo(500 / 15);
    expect(optOut.lines[0].boxHeight).toBeLessThan(two.lines[0].boxHeight!);
    expect(exact.lines[0].boxHeight).toBe(12);
    expect(three.lines[0].boxHeight).toBeCloseTo(optOut.lines[0].boxHeight!);

    doc.sections[1].linePitchPx = 40;
    layout.reflow(doc, constraints, [three], lines);
    expect(two.lines[0].boxHeight).toBe(40);
  });

  it("读取 Strict 的长度和百分数，并归一化写成 Transitional", async () => {
    const ns = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    const doc = reader.readPackage(DocxPackage.fromParts({ texts: {
      "word/document.xml": `<st:document xmlns:st="${ns}"><st:body>
        <st:p><st:pPr><st:ind st:start="0.5in"/><st:spacing st:before="3pt" st:line="11.25pt" st:lineRule="exact"/></st:pPr>
          <st:r><st:rPr><st:sz st:val="12pt"/></st:rPr><st:t>Strict</st:t></st:r></st:p>
        <st:tbl><st:tblPr><st:tblW st:type="pct" st:w="50%"/></st:tblPr>
          <st:tblGrid><st:gridCol st:w="2.54cm"/></st:tblGrid>
          <st:tr><st:trPr><st:trHeight st:hRule="exact" st:val="12.5pt"/></st:trPr>
            <st:tc><st:tcPr><st:tcMar><st:left st:type="dxa" st:w="0.1in"/></st:tcMar></st:tcPr><st:p/></st:tc>
          </st:tr></st:tbl>
        <st:sectPr><st:pgSz st:w="8.5in" st:h="11in"/><st:pgMar st:top="-0.25in"/></st:sectPr>
      </st:body></st:document>`,
    } }));
    const table = doc.paragraphs.toArray()[1].table!;
    expect(doc.paragraphs.head!.data.attrs).toMatchObject({ leftTwip: 720, before: "60", line: "225", lineRule: "exact" });
    expect(doc.paragraphs.head!.data.blocks[0].style.fontSizeHalfPoint).toBe(24);
    expect(table.width).toEqual({ type: "pct", value: 50 });
    expect(table.columns[0].width).toBeCloseTo(96);
    expect(table.rows[0].height).toBeCloseTo(50 / 3);
    expect(table.rows[0].cells[0].margin?.left).toBeCloseTo(9.6);
    expect(doc.sections[0]).toMatchObject({ pageWidthPx: 816, pageHeightPx: 1056, topMarginPx: -24 });
    const saved = await new DocxWriter().write(doc);
    expect((await DocxPackage.open(saved)).xml("word/document.xml")).toContain(`xmlns:w="${word}"`);
    const reopened = await reader.read(saved);
    expect(reopened.paragraphs.toArray()[1].table?.width).toEqual({ type: "pct", value: 50 });
    expect(reopened.sections[0].pageWidthPx).toBe(816);
    expect(reopened.paragraphs.head!.data.attrs.line).toBe("225");
  });

  it("按 Requires 选择兼容分支，只展开允许处理的扩展容器", () => {
    const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    const model = readBody(`
      <mc:AlternateContent>
        <mc:Choice Requires="w unsupported"><w:p><w:r><w:t>禁用</w:t></w:r></w:p></mc:Choice>
        <mc:Choice Requires="w"><w:p><w:r><w:t>当前</w:t></w:r></w:p></mc:Choice>
        <mc:Fallback><w:p><w:r><w:t>旧版</w:t></w:r></w:p></mc:Fallback>
      </mc:AlternateContent>
      <w:p><w:r><w:t>甲</w:t><unsupported:wrap><w:t>乙</w:t></unsupported:wrap><w:t>丙</w:t></w:r>
        <unsupported:discard><w:r><w:t>忽略</w:t></w:r></unsupported:discard>
        <w:smartTag><w:r><w:t>丁</w:t></w:r></w:smartTag>
        <mc:AlternateContent><mc:Choice Requires="unsupported"><w:r><w:t>禁用</w:t></w:r></mc:Choice>
          <mc:Fallback><w:r><w:t>回退</w:t></w:r></mc:Fallback>
        </mc:AlternateContent>
      </w:p>`, {}, `xmlns:mc="${mc}" xmlns:unsupported="urn:unknown" mc:Ignorable="unsupported" mc:ProcessContent="unsupported:wrap"`);
    expect(model.paragraphText()).toEqual(["当前", "甲乙丙丁回退"]);
  });

  it("保留首尾缺格和合并格网格，纵向续格按完整列跨度定位", async () => {
    const model = readBody(`<w:tbl>
      <w:tblGrid>${'<w:gridCol w:w="900"/>'.repeat(5)}</w:tblGrid>
      <w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/><w:wBefore w:w="900" w:type="dxa"/></w:trPr>
        <w:tc><w:tcPr><w:hMerge w:val="restart"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>甲</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:hMerge/></w:tcPr><w:p><w:r><w:t>乙</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>丙</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/></w:trPr>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>丁</w:t></w:r></w:p></w:tc>
      </w:tr></w:tbl>`);
    const saved = await new DocxWriter().write(model);
    const savedXml = (await DocxPackage.open(saved)).xml("word/document.xml")!;
    expect(savedXml).toContain('<w:gridBefore w:val="1"/>');
    expect(savedXml).toContain('<w:gridAfter w:val="1"/>');
    expect(savedXml).toContain('<w:gridSpan w:val="2"/>');
    expect(savedXml).not.toContain("<w:hMerge");
    for (const doc of [model, await reader.read(saved)]) {
      const table = doc.paragraphs.head!.data.table!;
      expect(table.rows[0].cells).toHaveLength(2);
      expect(table.rows[0].cells[0]).toMatchObject({ colIndex: 1, colSpan: 2, rowSpan: 2 });
      expect(table.rows[0].cells[0].document.paragraphText()).toEqual(["甲", "乙"]);
      expect(table.rows[1].cells).toHaveLength(1);
      expect(table.rows[1].cells[0].colIndex).toBe(3);
    }
  });

  it("解析主题字体槽与显式关闭的粗斜体，并保存兼容设置和字距", async () => {
    const theme = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const model = readBody(`<w:p><w:pPr><w:pStyle w:val="Bold"/></w:pPr>
      <w:r><w:rPr><w:rFonts w:ascii="Literal" w:asciiTheme="majorHAnsi" w:eastAsiaTheme="minorEastAsia"/>
        <w:lang w:eastAsia="zh-CN"/><w:b w:val="false"/><w:i w:val="off"/>
        <w:spacing w:val="30"/><w:kern w:val="24"/></w:rPr><w:t>A中</w:t></w:r>
    </w:p>`, {
      "word/styles.xml": `<w:styles xmlns:w="${word}"><w:style w:type="paragraph" w:styleId="Bold">
        <w:rPr><w:b/><w:i/></w:rPr></w:style></w:styles>`,
      "word/theme/theme1.xml": `<a:theme xmlns:a="${theme}"><a:themeElements><a:fontScheme>
        <a:majorFont><a:latin typeface="Theme Latin"/></a:majorFont>
        <a:minorFont><a:latin typeface="Minor Latin"/><a:ea typeface=""/><a:font script="Hans" typeface="Theme Hans"/></a:minorFont>
      </a:fontScheme></a:themeElements></a:theme>`,
      "word/settings.xml": `<w:settings xmlns:w="${word}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
    });
    const reopened = await reader.read(await new DocxWriter().write(model));
    for (const doc of [model, reopened]) {
      const style = doc.paragraphs.head!.data.blocks[0].style;
      expect(style).toMatchObject({
        wAscii: "Theme Latin", wEastAsia: "Theme Hans", bold: false, italic: false,
        characterSpacingTwip: 30, kerningHalfPoint: 24,
      });
      expect(doc.compatibilitySettings).toEqual([{ name: "compatibilityMode", uri: "http://schemas.microsoft.com/office/word", value: "15" }]);
      new WordStreamBuilder().buildStoryOnly(doc);
      new StoryLayout().layout(doc, { contentWidth: 400, contentHeight: 800, measurer: { measure: () => 10 } });
      expect(doc.words.head!.data.width).toBe(12);
    }
  });

  it("合并、清除样式制表位并以文档的小数分隔符为对齐基准", async () => {
    const doc = readBody(`<w:p><w:pPr><w:pStyle w:val="Tabs"/>
      <w:tabs><w:tab w:val="clear" w:pos="600"/><w:tab w:val="decimal" w:pos="1500"/></w:tabs>
      </w:pPr><w:r><w:tab/><w:t>12,5</w:t></w:r></w:p>`, {
      "word/styles.xml": `<w:styles xmlns:w="${word}"><w:style w:type="paragraph" w:styleId="Tabs"><w:pPr>
        <w:tabs><w:tab w:val="left" w:pos="600"/><w:tab w:val="right" w:pos="1800"/></w:tabs>
      </w:pPr></w:style></w:styles>`,
      "word/settings.xml": `<w:settings xmlns:w="${word}"><w:decimalSymbol w:val=","/></w:settings>`,
    });
    const paragraph = doc.paragraphs.head!.data;
    expect(paragraph.attrs.tabs?.map((stop) => stop.val)).toEqual(["clear", "decimal", "right"]);
    new WordStreamBuilder().buildStoryOnly(doc);
    new StoryLayout().layout(doc, { contentWidth: 400, contentHeight: 800, measurer: { measure: () => 10 } });
    expect(doc.words.toArray().find((word) => word.char === ",")?.left).toBe(100);
    expect((await reader.read(await new DocxWriter().write(doc))).decimalSymbol).toBe(",");
  });
  it("按复杂文种标记使用独立字体和字号，保留基线覆盖", async () => {
    const doc = readBody(`<w:p><w:r><w:rPr><w:rFonts w:ascii="Latin" w:cs="Complex"/>
      <w:cs/><w:sz w:val="20"/><w:szCs w:val="32"/><w:vertAlign w:val="baseline"/>
      </w:rPr><w:t>abc</w:t></w:r></w:p>`);
    for (const model of [doc, await reader.read(await new DocxWriter().write(doc))]) {
      const block = model.paragraphs.head!.data.blocks[0];
      expect(block.style).toMatchObject({ fontSizeHalfPoint: 20, fontSizeCsHalfPoint: 32, vertAlign: "baseline" });
      expect(block.getStyle(97)).toMatchObject({ fontFamily: "Complex", fontSizeHalfPoint: 32 });
    }
  });

  it("隐藏空的单元格结束标记时不使用该标记的行高", async () => {
    const row = (hidden: boolean) => `<w:tr><w:tc>
      ${hidden ? "<w:tcPr><w:hideMark/></w:tcPr>" : ""}
      <w:p><w:pPr><w:spacing w:line="1500" w:lineRule="exact"/></w:pPr></w:p>
    </w:tc></w:tr>`;
    const doc = readBody(`<w:tbl><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid>${row(true)}${row(false)}</w:tbl>`);
    const saved = await new DocxWriter().write(doc);
    expect((await DocxPackage.open(saved)).xml("word/document.xml")).toContain("<w:hideMark/>");
    for (const model of [doc, await reader.read(saved)]) {
      new WordStreamBuilder().buildStoryOnly(model);
      new StoryLayout().layout(model, { contentWidth: 400, contentHeight: 800, measurer: new FallbackMeasurer() });
      const table = model.paragraphs.head!.data.table!;
      expect(table.rowHeights[0]).toBeLessThan(60);
      expect(table.rowHeights[1]).toBeGreaterThanOrEqual(100);
    }
  });

  it("保存并重读装订线长度、节方向与文档设置", async () => {
    const doc = readBody(`<w:p/><w:sectPr><w:pgMar w:gutter="375"/><w:rtlGutter/></w:sectPr>`, {
      "word/settings.xml": `<w:settings xmlns:w="${word}"><w:mirrorMargins/><w:gutterAtTop/></w:settings>`,
    });
    const saved = await new DocxWriter().write(doc);
    expect((await DocxPackage.open(saved)).xml("word/document.xml")).toContain('w:gutter="375"');
    const reopened = await reader.read(saved);
    expect(reopened.sections[0]).toMatchObject({ gutterPx: 25, rtlGutter: true });
    expect(reopened).toMatchObject({ gutterAtTop: true, mirrorMargins: true });
  });
});
