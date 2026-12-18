import { halfPointToPx } from "../../shared/units";
import type { ParagraphAttrs } from "../../model/style/ParagraphAttrs";
import type { RunStyle } from "../../model/style/RunStyle";
import { StyleSheet } from "../../model/style/StyleSheet";
import { BinaryWord, DOC_TABLE, decodeText, readSprms, sliceBytes, type Sprm } from "./BinaryWord";
import { readTabs } from "./DocTabs";
import { binaryView } from "./CompoundFile";

const PALETTE = [undefined, "000000", "0000FF", "00FFFF", "00FF00", "FF00FF", "FF0000", "FFFF00",
  "FFFFFF", "000080", "008080", "008000", "800080", "800000", "808000", "808080", "C0C0C0"];

export function indexedColor(value: number): string | undefined {
  const color = PALETTE[value];
  return color && `#${color}`;
}

export function colorRef(view: DataView, at = 0): string | undefined {
  if (view.getUint8(at + 3) === 0xff) return undefined;
  return `#${[0, 1, 2].map((i) => view.getUint8(at + i).toString(16).padStart(2, "0")).join("")}`;
}

export function property(properties: Sprm[], code: number): DataView | undefined {
  for (let i = properties.length - 1; i >= 0; i--) {
    if (properties[i].code === code) return properties[i].operand;
  }
  return undefined;
}

export function byteProperty(properties: Sprm[], code: number): number | undefined {
  return property(properties, code)?.getUint8(0);
}

export function docStyleId(index: number): string {
  return `DocStyle${index}`;
}

export function paragraphProperties(properties: Sprm[], inheritedTabs?: ParagraphAttrs["tabs"]): ParagraphAttrs {
  const attrs: ParagraphAttrs = {};
  for (const { code, operand } of properties) {
    switch (code) {
      case 0xc60d:
      case 0xc615: {
        const tabs = readTabs(operand, code === 0xc615, attrs.tabs, inheritedTabs);
        if (tabs?.length) attrs.tabs = tabs;
        break;
      }
      case 0x4439: attrs.textAlignment = ["top", "center", "baseline", "bottom", "auto"][operand.getUint16(0, true)]; break;
      case 0x246d: attrs.contextualSpacing = String(operand.getUint8(0)); break;
      case 0x2403:
      case 0x2461: attrs.textAlign = ["left", "center", "right", "both", "distribute", "distribute"][operand.getUint8(0)]; break;
      case 0x2405: attrs.keepLines = String(operand.getUint8(0)); break;
      case 0x2406: attrs.keepNext = String(operand.getUint8(0)); break;
      case 0x2407: attrs.pageBreakBefore = String(operand.getUint8(0)); break;
      case 0x2431: attrs.widowControl = String(operand.getUint8(0)); break;
      case 0x2433: attrs.kinsoku = String(operand.getUint8(0)); break;
      case 0x2434: attrs.wordWrap = String(operand.getUint8(0)); break;
      case 0x2435: attrs.overflowPunct = String(operand.getUint8(0)); break;
      case 0x2437: attrs.autoSpaceDE = String(operand.getUint8(0)); break;
      case 0x2438: attrs.autoSpaceDN = String(operand.getUint8(0)); break;
      case 0x2447: attrs.snapToGrid = operand.getUint8(0) ? "1" : "0"; break;
      case 0x260a: attrs.ilvl = String(operand.getUint8(0)); break;
      case 0x460b: {
        const list = operand.getInt16(0, true);
        attrs.numId = String(list === -1 ? 0 : Math.abs(list));
        break;
      }
      case 0x2640: attrs.outlineLevel = Math.min(10, operand.getUint8(0) + 1); break;
      case 0x840e:
      case 0x845d: attrs.rightTwip = operand.getInt16(0, true); break;
      case 0x840f:
      case 0x845e: attrs.leftTwip = operand.getInt16(0, true); break;
      case 0x8411:
      case 0x8460: {
        const value = operand.getInt16(0, true);
        attrs.firstLineTwip = Math.max(0, value);
        attrs.hangingTwip = Math.max(0, -value);
        break;
      }
      case 0x6412: {
        const value = operand.getInt16(0, true);
        attrs.line = String(Math.abs(value));
        attrs.lineRule = operand.getInt16(2, true) ? "auto" : value < 0 ? "exact" : "atLeast";
        break;
      }
      case 0xa413: attrs.before = String(operand.getUint16(0, true)); break;
      case 0xa414: attrs.after = String(operand.getUint16(0, true)); break;
      // DOC 和 DOCX 模型都以百分之一字符存储，排版时再换算为像素。
      case 0x4455: attrs.rightChars = operand.getInt16(0, true); break;
      case 0x4456: attrs.leftChars = operand.getInt16(0, true); break;
      case 0x4457: {
        const value = operand.getInt16(0, true);
        attrs.firstLineChars = Math.max(0, value);
        attrs.hangingChars = Math.max(0, -value);
        break;
      }
      case 0x4458: attrs.beforeLines = String(operand.getInt16(0, true)); break;
      case 0x4459: attrs.afterLines = String(operand.getInt16(0, true)); break;
      case 0x245b: attrs.beforeAutospacing = String(operand.getUint8(0)); break;
      case 0x245c: attrs.afterAutospacing = String(operand.getUint8(0)); break;
    }
  }
  return attrs;
}

function toggled(value: number, base?: boolean): boolean {
  if (value === 128) return !!base;
  if (value === 129) return !base;
  return value === 1;
}

export class DocStyles {
  readonly sheet = new StyleSheet();
  private readonly fonts: string[];

  constructor(binary: BinaryWord) {
    this.fonts = readFonts(binary.table(DOC_TABLE.fonts));
    const bytes = binary.table(DOC_TABLE.styles);
    this.sheet.docDefaults = { before: "0", after: "0", line: "240", lineRule: "auto" };
    this.sheet.docDefaultRun = { fontSizeHalfPoint: 20, fontSizePx: halfPointToPx(20) };
    if (!bytes.length) return;
    const view = binaryView(bytes);
    const headerSize = view.getUint16(0, true);
    const info = binaryView(sliceBytes(bytes, 2, headerSize));
    const styleCount = info.getUint16(0, true);
    const baseSize = info.getUint16(2, true);
    if (headerSize >= 18) {
      this.sheet.docDefaultRun.wAscii = this.fonts[info.getUint16(12, true)];
      this.sheet.docDefaultRun.wEastAsia = this.fonts[info.getUint16(14, true)];
      this.sheet.docDefaultRun.wHAnsi = this.fonts[info.getUint16(16, true)];
    }
    const pending = new Map<number, Uint8Array>();
    let offset = 2 + headerSize;
    for (let index = 0; index < styleCount; index++) {
      const size = view.getUint16(offset, true);
      offset += 2;
      const style = sliceBytes(bytes, offset, size);
      offset += size;
      if (size >= baseSize + 4 && baseSize >= 6) pending.set(index, style);
    }
    // Base styles can follow their children in the file. Decode parents first so
    // toggle operands and tab deletions are relative to the inherited values.
    for (const index of pending.keys()) {
      const chain: [number, Uint8Array][] = [];
      let next = index;
      while (pending.has(next)) {
        const style = pending.get(next)!;
        pending.delete(next);
        chain.push([next, style]);
        next = binaryView(style).getUint16(2, true) >>> 4;
      }
      for (const [id, style] of chain.reverse()) this.addStyle(style, id, baseSize);
    }
    if (this.sheet.get(docStyleId(0))) this.sheet.defaultParagraphStyleId = docStyleId(0);
  }

  runProperties(properties: Sprm[], base: RunStyle, definition = false): RunStyle {
    const styleIndex = property(properties, 0x4a30)?.getUint16(0, true);
    const styleId = styleIndex === undefined ? undefined : docStyleId(styleIndex);
    const characterStyle = styleId ? this.sheet.get(styleId) : undefined;
    if (!definition && characterStyle?.type === "character") {
      base = { ...base, ...this.sheet.getResolved(characterStyle.styleId).runStyle, characterStyleId: characterStyle.styleId };
    }
    // Definitions contain only the differences from their parent. Runs also
    // expose inherited values for layout. A 0x80 toggle inherits in both cases.
    const style: RunStyle = definition ? {} : { ...base };
    for (const { code, operand } of properties) {
      if (definition && (code === 0x0835 || code === 0x0836 || code === 0x0837 || code === 0x083a)
          && operand.getUint8(0) === 0x80) continue;
      switch (code) {
        case 0x0835: style.bold = toggled(operand.getUint8(0), base.bold); break;
        case 0x0836: style.italic = toggled(operand.getUint8(0), base.italic); break;
        case 0x0837: style.strike = toggled(operand.getUint8(0), !!base.strike) ? "single" : undefined; break;
        case 0x083a: style.smallCaps = toggled(operand.getUint8(0), base.smallCaps); break;
        case 0x2a3e: style.underline = (["none", "single", "words", "double", "dotted", "", "thick", "dash", "dotDash", "dotDotDash", "", "wave"])[operand.getUint8(0)] || undefined; break;
        case 0x8840: style.characterSpacingTwip = operand.getInt16(0, true); break;
        case 0x484b: {
          const threshold = operand.getInt16(0, true);
          if (threshold >= 0 && threshold <= 3276) style.kerningHalfPoint = threshold;
          break;
        }
        case 0x4852: {
          const scale = operand.getUint16(0, true);
          if (scale >= 1 && scale <= 600) style.characterScale = scale;
          break;
        }
        case 0x2a42: style.color = indexedColor(operand.getUint8(0)); break;
        case 0x6870: style.color = colorRef(operand); break;
        case 0x2a0c: style.highlight = indexedColor(operand.getUint8(0)); break;
        case 0x4a43: {
          const size = operand.getUint16(0, true);
          if (size > 0 && size <= 3276) {
            style.fontSizeHalfPoint = size;
            style.fontSizePx = halfPointToPx(size);
          }
          break;
        }
        case 0x2a48: style.vertAlign = (["baseline", "superscript", "subscript"] as const)[operand.getUint8(0)]; break;
        case 0x286f: style.wHint = (["default", "eastAsia", "cs"] as const)[operand.getUint8(0)] ?? style.wHint; break;
        case 0x4a4f: style.wAscii = this.fonts[operand.getUint16(0, true)] ?? style.wAscii; break;
        case 0x4a50: style.wEastAsia = this.fonts[operand.getUint16(0, true)] ?? style.wEastAsia; break;
        case 0x4a51: style.wHAnsi = this.fonts[operand.getUint16(0, true)] ?? style.wHAnsi; break;
        case 0x4a5e: style.wCs = this.fonts[operand.getUint16(0, true)] ?? style.wCs; break;
      }
    }
    return style;
  }

  private addStyle(bytes: Uint8Array, index: number, baseSize: number): void {
    const view = binaryView(bytes);
    const builtin = view.getUint16(0, true) & 0xfff;
    const styleInfo = view.getUint16(2, true);
    const kind = styleInfo & 0xf;
    if (kind !== 1 && kind !== 2) return;
    const basedOn = styleInfo >>> 4;
    const nameLength = view.getUint16(baseSize, true) * 2;
    const name = decodeText(sliceBytes(bytes, baseSize + 2, nameLength), 2);
    let at = baseSize + nameLength + 4;
    const count = view.getUint16(4, true) & 0xf;
    const parent = this.sheet.getResolved(docStyleId(basedOn));
    let paragraphAttrs: ParagraphAttrs | undefined;
    let runStyle: RunStyle | undefined;
    for (let i = 0; i < count && i < (kind === 1 ? 2 : 1); i++) {
      const length = view.getUint16(at, true);
      const upx = sliceBytes(bytes, at + 2, length);
      if (kind === 1 && i === 0) paragraphAttrs = paragraphProperties(readSprms(upx.subarray(2)), parent.paragraphAttrs.tabs);
      else runStyle = this.runProperties(readSprms(upx), parent.runStyle, true);
      at += 2 + length + (length % 2);
    }
    if (kind === 1 && builtin >= 1 && builtin <= 9) {
      paragraphAttrs = { ...paragraphAttrs, outlineLevel: paragraphAttrs?.outlineLevel ?? builtin };
    }
    this.sheet.add({ styleId: docStyleId(index), docBuiltin: builtin, name, type: kind === 1 ? "paragraph" : "character",
      basedOn: basedOn === 0xfff ? undefined : docStyleId(basedOn), paragraphAttrs, runStyle });
  }
}

function readFonts(bytes: Uint8Array): string[] {
  if (!bytes.length) return [];
  const view = binaryView(bytes);
  const unicode = view.getUint16(0, true) === 0xffff;
  const header = unicode ? 2 : 0;
  const count = view.getUint16(header, true);
  const extra = view.getUint16(header + 2, true);
  const fonts: string[] = [];
  let offset = header + 4;
  for (let i = 0; i < count; i++) {
    const size = view.getUint8(offset) + 1;
    const font = sliceBytes(bytes, offset, size);
    fonts.push(decodeText(font.subarray(40, 40 + Math.floor((font.length - 40) / 2) * 2), 2).split("\0", 1)[0]);
    offset += size + extra;
  }
  return fonts;
}
