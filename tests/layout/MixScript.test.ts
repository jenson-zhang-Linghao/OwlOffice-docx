import { describe, expect, it } from "vitest";
import { Block } from "../../src/model/block/Block";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Document } from "../../src/model/document/Document";
import { Word } from "../../src/model/inline/Word";
import { Line } from "../../src/model/line/Line";
import { LinkedList } from "../../src/model/list/LinkedList";
import { WordStreamBuilder } from "../../src/model/flatten/WordStreamBuilder";
import { FallbackMeasurer } from "../../src/layout/measure/FallbackMeasurer";
import { MeasurePass } from "../../src/layout/measure/MeasurePass";
import { StoryLayout } from "../../src/layout/StoryLayout";
import { WrapFlow } from "../../src/layout/anchor/WrapFlow";
import { LinePositioner } from "../../src/layout/line/LinePositioner";
import { TokenBuilder } from "../../src/layout/token/TokenBuilder";
import type { Line as LineModel } from "../../src/model/line/Line";

function paragraph(text: string): Paragraph {
  const block = new Block();
  block.text = text;
  const item = new Paragraph(1);
  item.addBlock(block);
  return item;
}

function doc(text: string): Document {
  const document = new Document();
  document.addParagraph(paragraph(text));
  new WordStreamBuilder().buildStoryOnly(document);
  return document;
}

function layout(document: Document, width: number) {
  return new StoryLayout().layout(document, {
    contentWidth: width,
    contentHeight: 800,
    measurer: new FallbackMeasurer(),
    paginate: false,
  });
}

function lineText(line: LineModel): string {
  const chars: string[] = [];
  let node = line.startNode;
  for (let i = 0; i < line.length; i += 1) {
    if (node?.data.kind === "text" && !node.data.isEnterChar()) {
      chars.push(node.data.char);
    }
    node = node?.next ?? null;
  }
  return chars.join("");
}

function glyph(char: string, width: number): Word {
  const word = new Word();
  word.char = char;
  word.intChar = char.codePointAt(0) ?? 0;
  word.width = width;
  word.kernedWidth = width;
  word.height = 14;
  return word;
}

describe("字偶距", () => {
  const measurer = {
    measure: () => 10,
    kerning: (pair: string) => pair === "AV" ? -2 : 0,
  };

  it("只对达到阈值的字对调整宽度，重排和绕排不重复调整", () => {
    const document = doc("AVAV");
    const p = document.paragraphs.head!.data;
    const style = p.blocks[0].style;
    style.fontSizePx = 16;
    style.kerningHalfPoint = 24;
    const engine = new StoryLayout();
    const constraints = { contentWidth: 36, contentHeight: 400, measurer };
    const lines = engine.layout(document, constraints);
    expect(lines).toHaveLength(1);
    expect(lines[0].getWord(1)?.left).toBe(8);
    const wrapped = new WrapFlow().reflow(document, [], [], constraints);
    expect(wrapped.lines[0].totalCharWidth).toBe(36);

    style.kerningHalfPoint = 25;
    const updated = engine.reflow(document, constraints, [p], lines, document.words.head!);
    expect(updated.map(lineText)).toEqual(["AVA", "V"]);
    expect(updated[0].getWord(1)?.left).toBe(10);
    style.kerningHalfPoint = 0;
    expect(engine.layout(document, constraints)[0].totalCharWidth).toBe(30);
  });

  it("水平缩放同步缩放字偶距，跨行字对还原字宽", () => {
    const document = doc("AVAV");
    Object.assign(document.paragraphs.head!.data.blocks[0].style, { characterScale: 150, kerningHalfPoint: 20 });
    const lines = new StoryLayout().layout(document, { contentWidth: 42, contentHeight: 400, measurer });
    expect(lines.map(lineText)).toEqual(["AVA", "V"]);
    expect(lines[0].getWord(0)?.kernedWidth).toBe(12);
    expect(lines[0].getWord(2)?.kernedWidth).toBe(15);
    expect(lines[0].totalCharWidth).toBe(42);
  });
});

describe("中西文间距", () => {
  it("括号紧贴西文，编辑重排时延续文档的压缩设置", () => {
    const document = doc("测试（VLLM）");
    document.characterSpacingControl = "compressPunctuation";
    const layout = new StoryLayout();
    const constraints = { contentWidth: 200, contentHeight: 800, measurer: new FallbackMeasurer(), paginate: false };
    const lines = layout.layout(document, constraints);
    const paragraph = document.paragraphs.head!.data;
    paragraph.blocks[0].text = "再试（VLLM）";
    new WordStreamBuilder().buildStoryOnly(document);
    const updated = layout.reflow(document, constraints, [paragraph], lines, document.words.head!);
    expect(lineText(updated[0])).toBe("再试（VLLM）");
    const brackets = document.words.toArray().filter((word) => word.char === "（" || word.char === "）");
    expect(brackets.map((word) => word.kernedWidth)).toEqual([7, 7]);
    expect(document.words.toArray().every((word) => word.spacingAfter === 0)).toBe(true);
  });

  it("汉字和英文之间留四分之一个汉字，两边一样宽", () => {
    const eastThenWest = layout(doc("中A"), 200);
    const first = eastThenWest[0].startNode!.data;
    const second = eastThenWest[0].startNode!.next!.data;
    expect(first.kernedWidth).toBeCloseTo(17.5, 5);
    expect(second.kernedWidth).toBeCloseTo(7, 5);

    const westThenEast = layout(doc("A中"), 200);
    const latin = westThenEast[0].startNode!.data;
    const han = westThenEast[0].startNode!.next!.data;
    expect(latin.kernedWidth).toBeCloseTo(10.5, 5);
    expect(han.kernedWidth).toBeCloseTo(14, 5);
  });

  it("关掉中西文间距后不再加那一截空隙", () => {
    const document = doc("中A");
    document.paragraphs.head!.data.attrs.autoSpaceDE = "0";
    const lines = layout(document, 200);
    expect(lines[0].startNode!.data.kernedWidth).toBeCloseTo(14, 5);
  });

  it("换行后行尾不留下给下一个英文单词的空隙", () => {
    const lines = layout(doc("中Hello"), 40).filter((line) => line.type === "");
    expect(lineText(lines[0])).toBe("中");
    expect(lines[0].startNode!.data.kernedWidth).toBeCloseTo(14, 5);
    expect(lineText(lines[1])).toBe("Hello");
  });

  it("半角括号按半个字宽，全角括号按整字", () => {
    const measurer = new FallbackMeasurer();
    const pass = new MeasurePass();
    const half = new Word();
    half.char = "(";
    half.intChar = 40;
    half.block = new Block();
    half.block.style = { fontSizePx: 14 };
    const full = new Word();
    full.char = "（";
    full.intChar = 0xff08;
    full.block = new Block();
    full.block.style = { fontSizePx: 14 };
    pass.measureWord(half, measurer);
    pass.measureWord(full, measurer);
    expect(half.width).toBeCloseTo(7, 5);
    expect(full.width).toBeCloseTo(14, 5);
  });
});

describe("中西文断行", () => {
  it("don't 和 café 各自是一个词", () => {
    const contraction = new TokenBuilder().build(doc("don't").words.head);
    expect(contraction[0].kind).toBe("latin");
    expect(contraction[0].length).toBe(5);
    const accented = new TokenBuilder().build(doc("café").words.head);
    expect(accented[0].kind).toBe("latin");
    expect(accented[0].length).toBe(4);
  });

  it("字母和数字连在一起换行", () => {
    const lines = layout(doc("测Windows10"), 70).filter((line) => line.type === "");
    expect(lineText(lines[0])).toBe("测");
    expect(lineText(lines[1])).toBe("Windows10");
  });

  it("连字符留在上一截的末尾", () => {
    const lines = layout(doc("测测well-known"), 62).filter((line) => line.type === "");
    expect(lineText(lines[0])).toBe("测测");
    expect(lineText(lines[1])).toBe("well-");
    expect(lineText(lines[2])).toBe("known");
  });

  it("允许西文在单词中间换行时按字母断开", () => {
    const kept = layout(doc("测Hello"), 36).filter((line) => line.type === "");
    expect(lineText(kept[0])).toBe("测");
    expect(lineText(kept[1])).toBe("Hello");

    const document = doc("测Hello");
    document.paragraphs.head!.data.attrs.wordWrap = "0";
    const broken = layout(document, 36).filter((line) => line.type === "");
    expect(lineText(broken[0])).toBe("测He");
    expect(lineText(broken[1])).toBe("llo");
  });
});

describe("两端对齐的中西文", () => {
  it.each([false, true])("两端对齐时只收紧当前行需要的标点留白，单元格 %s", (cell) => {
    const document = doc("好好好好。接着是一段文字");
    document.fitDocxCellPunctuation = cell;
    document.characterSpacingControl = "compressPunctuation";
    const paragraph = document.paragraphs.head!.data;
    paragraph.attrs.textAlign = "both";
    const engine = new StoryLayout();
    const constraints = {
      contentWidth: 69,
      contentHeight: 800,
      measurer: { measure: () => 14, inkBounds: () => ({ left: 1, right: 5 }) },
      paginate: false,
    };
    const lines = engine.layout(document, constraints);
    expect(lineText(lines[0])).toBe("好好好好。");
    expect(lines[0].getWord(0)?.kernedWidth).toBe(14);
    expect(lines[0].getWord(4)).toMatchObject({ char: "。", width: 14, kernedWidth: 13, inkOffsetX: 0 });
    expect(lines[0].totalCharWidth).toBe(69);

    const wrapped = new WrapFlow().reflow(document, [], [], constraints);
    expect(wrapped.lines[0].getWord(4)?.kernedWidth).toBe(13);
    const roomy = engine.layout(document, { ...constraints, contentWidth: 71 });
    const period = roomy[0].getWord(4)!;
    expect(period.kernedWidth).toBeGreaterThanOrEqual(14);
    expect(period.width).toBe(14);
  });

  it("书名号两侧按可用留白收紧，宽行重排后清除偏移", () => {
    const document = doc("甲《乙》丙丁");
    document.characterSpacingControl = "compressPunctuation";
    document.paragraphs.head!.data.attrs.textAlign = "both";
    const engine = new StoryLayout();
    const constraints = {
      contentWidth: 64,
      contentHeight: 800,
      measurer: {
        measure: () => 14,
        inkBounds: (text: string) => text === "《" ? { left: 6, right: 12 } : { left: 2, right: 8 },
      },
    };
    const tight = engine.layout(document, constraints);
    expect(lineText(tight[0])).toBe("甲《乙》丙");
    expect(tight[0].getWord(1)).toMatchObject({ width: 14, kernedWidth: 11, inkOffsetX: -3 });
    expect(tight[0].getWord(3)).toMatchObject({ width: 14, kernedWidth: 11, inkOffsetX: 0 });
    const wide = engine.layout(document, { ...constraints, contentWidth: 100 });
    expect(wide[0].getWord(1)).toMatchObject({ kernedWidth: 14, inkOffsetX: 0 });
  });

  it("行末数字不预留给下一行汉字的混排间距，绕排与正文一致", () => {
    const document = doc("甲乙1234丙");
    document.characterSpacingControl = "compressPunctuation";
    document.paragraphs.head!.data.attrs.textAlign = "both";
    const constraints = { contentWidth: 60, contentHeight: 400, measurer: new FallbackMeasurer() };
    const lines = new StoryLayout().layout(document, constraints);
    expect(lines.map(lineText)).toEqual(["甲乙1234", "丙"]);
    expect(lines[0].getLastNode()?.data.spacingAfter).toBe(0);
    const wrapped = new WrapFlow().reflow(document, [], [], constraints);
    expect(wrapped.lines.map(lineText)).toEqual(["甲乙1234", "丙"]);
  });

  it("普通逗号最多借半个字位，连续标点可用相邻留白，行首书名号保持原宽", () => {
    const first = (text: string, contentWidth: number) => {
      const document = doc(text);
      document.characterSpacingControl = "compressPunctuation";
      document.paragraphs.head!.data.attrs.textAlign = "both";
      return new StoryLayout().layout(document, {
        contentWidth, contentHeight: 800,
        measurer: { measure: () => 14, inkBounds: (char) => char === "《" ? { left: 8, right: 13 } : { left: 0, right: 5 } },
      })[0];
    };
    expect(lineText(first("甲，乙丙丁戊", 64))).toBe("甲，乙丙丁");
    expect(lineText(first("甲，乙，丙丁戊", 74))).toBe("甲，乙，丙");
    expect(lineText(first("甲》，乙丙丁戊", 74))).toBe("甲》，乙丙丁");
    expect(first("《甲乙丙丁戊", 64).getWord(0)?.kernedWidth).toBe(14);
  });

  it("段尾一个汉字可用多个标点的留白，正文和绕排行为一致", () => {
    const document = doc("甲，乙，丙丁。");
    document.characterSpacingControl = "compressPunctuation";
    const attrs = document.paragraphs.head!.data.attrs;
    attrs.textAlign = "both";
    const constraints = {
      contentWidth: 74, contentHeight: 800,
      measurer: { measure: () => 14, inkBounds: () => ({ left: 0, right: 5 }) },
    };
    const engine = new StoryLayout();
    const lines = engine.layout(document, constraints);
    expect(lineText(lines[0])).toBe("甲，乙，丙丁。");
    expect(lines[0].getWord(1)?.kernedWidth).toBeCloseTo(9);
    expect(lines[0].getWord(3)?.kernedWidth).toBeCloseTo(9);
    expect(lineText(new WrapFlow().reflow(document, [], [], constraints).lines[0])).toBe("甲，乙，丙丁。");
    attrs.overflowPunct = "0";
    expect(lineText(engine.layout(document, constraints)[0])).toBe("甲，乙，丙");
    attrs.overflowPunct = "1";
    const narrow = engine.layout(document, { ...constraints, contentWidth: 69 });
    expect(lineText(narrow[0])).toBe("甲，乙，丙");
  });

  it("行中不能既挤压前面的逗号又悬挂下一处逗号", () => {
    const document = doc("甲，乙丙丁，戊己");
    document.characterSpacingControl = "compressPunctuation";
    document.paragraphs.head!.data.attrs.textAlign = "both";
    const constraints = { contentWidth: 65, contentHeight: 800,
      measurer: { measure: () => 14, inkBounds: () => ({ left: 0, right: 5 }) } };
    const lines = new StoryLayout().layout(document, constraints);
    expect(lineText(lines[0])).toBe("甲，乙丙");
    expect(lineText(new WrapFlow().reflow(document, [], [], constraints).lines[0])).toBe("甲，乙丙");
  });

  it("正文允许行末悬挂一个标点，关闭后遵守行首禁则", () => {
    const document = doc("正文这里词，后面有文字");
    document.characterSpacingControl = "compressPunctuation";
    const attrs = document.paragraphs.head!.data.attrs;
    attrs.textAlign = "both";
    expect(lineText(layout(document, 70)[0])).toBe("正文这里词，");
    attrs.overflowPunct = "0";
    expect(lineText(layout(document, 70)[0])).toBe("正文这里");
  });

  it("DOCX 单元格换行时让逗号与前一个字留在同一行", () => {
    const document = doc("正文这里词，后面有文字");
    document.fitDocxCellPunctuation = true;
    document.characterSpacingControl = "compressPunctuation";
    document.paragraphs.head!.data.attrs.textAlign = "both";
    const lines = new StoryLayout().layout(document, {
      contentWidth: 70,
      contentHeight: 800,
      measurer: { measure: () => 14, inkBounds: () => ({ left: 1, right: 5 }) },
      paginate: false,
    });
    expect(lineText(lines[0])).toBe("正文这里");
    expect(lineText(lines[1])).toMatch(/^词，/);
    expect(lines[0].totalCharWidth).toBeLessThanOrEqual(70);
  });

  it("多余空隙加在汉字和单词两侧，不加进字母里面", () => {
    const chars = [glyph("你", 17.5), glyph("A", 7), glyph("B", 10.5), glyph("你", 14)];
    const list = new LinkedList<Word>();
    for (const item of chars) {
      list.append(item);
    }
    const line = new Line();
    line.startNode = list.head;
    line.length = chars.length;
    line.isLast = false;
    const paragraph = new Paragraph(1);
    paragraph.attrs.textAlign = "both";
    line.paragraph = paragraph;
    new LinePositioner().place(line, 77);
    expect(chars[1].kernedWidth).toBeCloseTo(7, 5);
    expect(chars[2].left).toBeCloseTo(chars[1].left + chars[1].kernedWidth, 5);
    expect(chars[3].left).toBeGreaterThan(chars[2].left + 10.5);
  });
});
