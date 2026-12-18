import { wordCellInsets, type TableBorder, type TableBorders, type TableInsets } from "../../model/table/Table";
import { twipToPx } from "../../shared/units";
import type { Sprm } from "./BinaryWord";
import { colorRef, indexedColor, property } from "./DocStyles";

export const cellSides = ["top", "left", "bottom", "right"] as const;
export const tableSides = [...cellSides, "insideH", "insideV"] as const;
export const borderSides = [...cellSides, "tl2br", "tr2bl"] as const;
export const borderTypes = ["nil", "single", "thick", "double", "", "hair", "dotted", "dashed", "dotDash", "dotDotDash", "triple"];
export const shadingCodes = [0xd612, 0xd616, 0xd60c];
export const rawShadingCodes = [0xd670, 0xd671, 0xd672];

function readBorder(view: DataView, offset: number, modern: boolean): TableBorder {
  const format = offset + (modern ? 4 : 0);
  const type = view.getUint8(format + 1);
  return {
    type: borderTypes[type] || (type === 255 ? "nil" : "single"),
    size: type === 255 ? "0" : String(view.getUint8(format)),
    color: modern ? colorRef(view, offset) : indexedColor(view.getUint8(offset + 2)),
  };
}

export function readBorders(view: DataView, offset: number, count: number, modern: boolean): TableBorders {
  const size = modern ? 8 : 4;
  const result: TableBorders = {};
  for (let i = 0; i < count && offset + size <= view.byteLength; i++, offset += size) {
    result[tableSides[i]] = readBorder(view, offset, modern);
  }
  return result;
}

// The editor represents flat fills. A solid pattern uses the foreground color.
function shading(data: DataView, at: number, fallback?: string): string | undefined {
  const pattern = data.getUint16(at + 8, true);
  if (pattern === 0xffff) return fallback; // ShdNil inherits the table fill
  return colorRef(data, at + (pattern === 1 ? 0 : 4));
}

function rowFills(properties: Sprm[], count: number) {
  const table = property(properties, 0xd660);
  const fallback = table && table.byteLength >= 10 ? shading(table, 0) : undefined;
  const fills = Array<string | undefined>(count).fill(fallback);
  const old = property(properties, 0xd609);
  if (old) {
    for (let i = 0; i < count && 2 * i + 2 <= old.byteLength; i++) {
      const value = old.getUint16(i * 2, true);
      const color = indexedColor((value >> ((value >> 10) === 1 ? 0 : 5)) & 31);
      if (color) fills[i] = color.toLowerCase();
    }
  }
  // Word stores at most 22 SHDs in each of three groups. Later versions
  // also carry raw, pre-style records. Prefer resolved colors when available.
  for (const [group, code] of shadingCodes.entries()) {
    const data = property(properties, code) ?? property(properties, rawShadingCodes[group]);
    if (!data) continue;
    const first = group * 22;
    for (let j = 0; j < 22 && first + j < count && 10 * j + 10 <= data.byteLength; j++) {
      fills[first + j] = shading(data, 10 * j, fallback);
    }
  }
  return fills;
}

export function readRowFormat(properties: Sprm[], count: number, borders: (TableBorders | undefined)[]) {
  const fills = rowFills(properties, count);
  const margins: Partial<TableInsets>[] = [];
  const defaults = wordCellInsets();
  const hideMarks: boolean[] = [];
  const gap = property(properties, 0x9602)?.getInt16(0, true);
  if (gap != null && gap >= 0) defaults.left = defaults.right = twipToPx(gap);
  for (const [j, side] of cellSides.entries()) {
    const colors = property(properties, 0xd61a + j);
    if (!colors) continue;
    for (let i = 0; i < count && 4 * i + 4 <= colors.byteLength; i++) {
      const border = borders[i]?.[side];
      const color = colorRef(colors, i * 4);
      if (border && color) border.color = color;
    }
  }
  for (const { code, operand } of properties) {
    if (operand.byteLength < 3) continue;
    const first = operand.getUint8(0);
    const limit = Math.min(count, operand.getUint8(1));
    const mask = operand.getUint8(2);
    if ((code === 0xd634 || code === 0xd632) && operand.byteLength >= 6) {
      const unit = operand.getUint8(3);
      if (unit !== 0 && unit !== 3) continue;
      const width = unit === 0 ? 0 : twipToPx(operand.getUint16(4, true));
      for (const [bit, side] of cellSides.entries()) {
        if (!(mask & (1 << bit))) continue;
        if (code === 0xd634) defaults[side] = width;
        else for (let i = first; i < limit; i++) (margins[i] ??= {})[side] = width;
      }
    } else if ((code === 0xd62f || code === 0xd620) && operand.byteLength >= (code === 0xd62f ? 11 : 7)) {
      const border = readBorder(operand, 3, code === 0xd62f);
      for (let i = first; i < limit; i++) {
        for (const [bit, side] of borderSides.entries()) {
          if (mask & (1 << bit)) (borders[i] ??= {})[side] = { ...border };
        }
      }
    } else if ((code === 0xd62d || code === 0xd62e) && operand.byteLength >= 12) {
      for (let i = first; i < limit; i += code === 0xd62e ? 2 : 1) fills[i] = shading(operand, 2);
    } else if (code === 0xd642) {
      for (let i = first; i < limit; i++) hideMarks[i] = mask === 1;
    }
  }
  return { fills, margins, defaults, hideMarks };
}
