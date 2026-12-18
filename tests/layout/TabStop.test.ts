import { describe, expect, it } from "vitest";
import { LinePositioner } from "../../src/layout/line/LinePositioner";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Word } from "../../src/model/inline/Word";
import { Line } from "../../src/model/line/Line";
import { LinkedList } from "../../src/model/list/LinkedList";

describe("制表位", () => {
  it("中部和对齐把制表符后面的文字放到停止位上", () => {
    const chars = [
      word("左", 40),
      word("\t", 8),
      word("中", 20),
      word("\t", 8),
      word("右", 20),
    ];
    const list = new LinkedList<Word>();
    for (const item of chars) {
      list.append(item);
    }
    const line = new Line();
    line.startNode = list.head;
    line.length = chars.length;
    const paragraph = new Paragraph(1);
    paragraph.attrs.tabs = [
      { posPx: 276, val: "center" },
      { posPx: 553, val: "right", leader: "dot" },
    ];
    line.paragraph = paragraph;
    new LinePositioner().place(line, 600);
    expect(chars[1].tabLeader).toBeUndefined();
    expect(chars[3].tabLeader).toBe("dot");
    expect(chars[2].left).toBeCloseTo(266, 0);
    expect(chars[4].left + chars[4].kernedWidth).toBeCloseTo(553, 0);
  });

  it("分散对齐把不是最后一行的字也拉开", () => {
    const chars = [word("甲", 10), word("乙", 10), word("丙", 10)];
    const list = new LinkedList<Word>();
    for (const item of chars) {
      list.append(item);
    }
    const line = new Line();
    line.startNode = list.head;
    line.length = chars.length;
    line.isLast = false;
    const paragraph = new Paragraph(1);
    paragraph.attrs.textAlign = "distribute";
    line.paragraph = paragraph;
    new LinePositioner().place(line, 100);
    expect(chars[1].left).toBeCloseTo(45, 0);
    expect(chars[2].left).toBeCloseTo(90, 0);
  });
});

function word(char: string, width: number): Word {
  const item = new Word();
  item.char = char;
  item.kernedWidth = width;
  item.width = width;
  item.height = 16;
  return item;
}
