import { Numbering, type NumberingLevel } from "../../model/style/Numbering";
import type { ParagraphAttrs } from "../../model/style/ParagraphAttrs";
import { BinaryWord, DOC_TABLE, decodeText, readSprms, sliceBytes } from "./BinaryWord";
import { binaryView } from "./CompoundFile";
import { DocStyles, paragraphProperties } from "./DocStyles";

export const FORMATS: Record<number, string> = {
  0: "decimal", 1: "upperRoman", 2: "lowerRoman", 3: "upperLetter", 4: "lowerLetter", 5: "ordinal",
  6: "cardinalText", 7: "ordinalText", 8: "hex", 10: "ideographDigital", 11: "japaneseCounting",
  14: "decimalFullWidth", 18: "decimalEnclosedCircle", 22: "decimalZero", 23: "bullet",
  24: "ganada", 25: "chosung", 26: "decimalEnclosedFullstop", 27: "decimalEnclosedParen",
  28: "decimalEnclosedCircleChinese", 30: "ideographTraditional", 31: "ideographZodiac",
  33: "taiwaneseCounting", 35: "taiwaneseDigital", 37: "chineseCounting", 38: "chineseLegalSimplified",
  39: "chineseCountingThousand", 255: "none",
};

const indentGroups = [
  ["leftTwip", "leftChars"],
  ["rightTwip", "rightChars"],
  ["firstLineTwip", "hangingTwip", "firstLineChars", "hangingChars"],
] as const;

/** List PAPX overrides the style, but only for indents defined on this level. */
export function listParagraphBase(style: ParagraphAttrs, level: NumberingLevel, direct: ParagraphAttrs): ParagraphAttrs {
  const base = { ...style };
  for (const keys of indentGroups) {
    if (!keys.some(key => level[key] != null)) continue;
    // A paragraph may reset the character count to zero and still use the
    // level's twips. A local length or nonzero character count replaces both.
    // Keep the local unit explicit on export even when the value coincides
    // with the fallback length stored alongside a character indent.
    const local = keys.some(key => level[key] != null && direct[key] == null) &&
      keys.some(key => key.endsWith("Twip") ? direct[key] != null : !!direct[key]);
    for (const key of keys) {
      if (!local && level[key] != null) base[key] = level[key];
      else delete base[key];
    }
  }
  return base;
}

function readLevel(bytes: Uint8Array, at: number, styles: DocStyles): { level: NumberingLevel; end: number } {
  const view = binaryView(sliceBytes(bytes, at, 28));
  const papxSize = view.getUint8(25);
  const chpxSize = view.getUint8(24);
  const papx = paragraphProperties(readSprms(sliceBytes(bytes, at + 28, papxSize)));
  const chpx = styles.runProperties(readSprms(sliceBytes(bytes, at + 28 + papxSize, chpxSize)), {});
  const strOffset = at + 28 + papxSize + chpxSize;
  const strBytes = binaryView(sliceBytes(bytes, strOffset, 2)).getUint16(0, true) * 2;
  const label = decodeText(sliceBytes(bytes, strOffset + 2, strBytes), 2).split("");
  for (let i = 0; i < 9; i++) {
    const index = view.getUint8(6 + i) - 1;
    const level = label[index]?.charCodeAt(0);
    if (level !== undefined && level < 9) label[index] = `%${level + 1}`;
  }
  return {
    level: {
      start: Math.max(0, view.getInt32(0, true)),
      numFmt: FORMATS[view.getUint8(4)] ?? "decimal",
      lvlText: label.join("").replace(/[\u0000-\u001f]/g, ""),
      lvlJc: ["left", "center", "right"][view.getUint8(5) & 3],
      legal: (view.getUint8(5) & 4) !== 0,
      suff: ["tab", "space", "nothing"][view.getUint8(15)],
      font: chpx.wAscii ?? chpx.wHAnsi,
      leftTwip: papx.leftTwip, leftChars: papx.leftChars,
      rightTwip: papx.rightTwip, rightChars: papx.rightChars,
      firstLineTwip: papx.firstLineTwip, firstLineChars: papx.firstLineChars,
      hangingTwip: papx.hangingTwip, hangingChars: papx.hangingChars,
    },
    end: strOffset + 2 + strBytes,
  };
}

export function readNumbering(binary: BinaryWord, styles: DocStyles): Numbering {
  const numbering = new Numbering();
  const definitions = binary.table(DOC_TABLE.listDefinitions);
  const overrides = binary.table(DOC_TABLE.listOverrides);
  if (!definitions.length || !overrides.length) return numbering;
  const levels = binary.listLevels();
  const lists = new Map<number, NumberingLevel[]>();
  const defs = binaryView(definitions);
  const count = defs.getUint16(0, true);
  if (2 + count * 28 > definitions.length) throw new Error(".doc 列表定义不完整");
  let pos = 0;
  for (let i = 0; i < count; i++) {
    const at = 2 + i * 28;
    const listId = defs.getUint32(at, true);
    const simple = (defs.getUint8(at + 26) & 1) !== 0;
    const list: NumberingLevel[] = [];
    for (let j = 0; j < (simple ? 1 : 9); j++) {
      const { level, end } = readLevel(levels, pos, styles);
      pos = end;
      list.push(level);
    }
    lists.set(listId, list);
  }

  const lfo = binaryView(overrides);
  const instances = lfo.getUint32(0, true);
  let dataOffset = 4 + instances * 16;
  if (dataOffset > overrides.length) throw new Error(".doc 列表实例不完整");
  for (let i = 0; i < instances; i++) {
    const at = 4 + i * 16;
    const list = [...(lists.get(lfo.getUint32(at, true)) ?? [])];
    const overrideCount = lfo.getUint8(at + 12);
    dataOffset += 4; // Main document CP stored before each instance's level overrides.
    for (let j = 0; j < overrideCount; j++) {
      const start = lfo.getInt32(dataOffset, true);
      const flags = lfo.getUint8(dataOffset + 4);
      const index = flags & 0xf;
      dataOffset += 8;
      if (flags & 0x20) {
        const override = readLevel(overrides, dataOffset, styles);
        dataOffset = override.end;
        list[index] = override.level;
      } else if ((flags & 0x10) && list[index]) {
        list[index] = { ...list[index], start: Math.max(0, start) };
      }
    }
    list.forEach((level, index) => numbering.setLevel(String(i + 1), String(index), { ...level, ilvl: index }));
  }
  return numbering;
}
