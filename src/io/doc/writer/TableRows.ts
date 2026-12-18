import { DEFAULT_CELL_INSETS, type Table, type TableBorder, type TableCell, type TableInsets, type TableRow } from "../../../model/table/Table";
import { pxToTwip } from "../../../shared/units";
import { borderSides, borderTypes, cellSides, rawShadingCodes, shadingCodes, tableSides } from "../DocTableFormat";
import { Bytes } from "./Bytes";
import { choice, palette } from "./Properties";

function color(out: Bytes, value?: string) {
  const hex = value?.replace(/^#/, "");
  if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return out.u32(0xff000000);
  const rgb = parseInt(hex, 16);
  return out.u8(rgb >> 16).u8(rgb >> 8).u8(rgb).u8(0);
}

function border(out: Bytes, value?: TableBorder, modern = false) {
  const type = choice(borderTypes, value?.type, value?.type && value.type !== "none" ? 1 : 0);
  if (modern) color(out, value?.color);
  out.u8(type ? Number(value?.size ?? 4) : 0).u8(type);
  if (modern) out.u16(0);
  else out.u8(palette(value?.color)).u8(0);
}

function padding(out: Bytes, values: Partial<TableInsets>, cell?: number) {
  const masks = new Map<number, number>();
  for (const [bit, side] of cellSides.entries()) {
    const value = values[side];
    if (value == null) continue;
    const width = Math.max(0, Math.min(31680, pxToTwip(value)));
    masks.set(width, (masks.get(width) ?? 0) | (1 << bit));
  }
  const start = cell ?? 0;
  for (const [width, mask] of masks) {
    out.u16(cell == null ? 0xd634 : 0xd632).u8(6).u8(start).u8(start + 1).u8(mask).u8(3).u16(width);
  }
}

function fills(out: Bytes, cells: TableCell[]) {
  if (!cells.some(cell => cell.fill)) return;
  out.u16(0xd609).u8(2 * cells.length);
  for (const cell of cells) out.u16(palette(cell.fill) << 5);
  for (let start = 0; start < cells.length; start += 22) {
    const group = start / 22;
    const data = new Bytes();
    for (const cell of cells.slice(start, start + 22)) color(data.u32(0xff000000), cell.fill).u16(0);
    out.u16(shadingCodes[group]).u8(data.length).add(data.bytes());
    out.u16(rawShadingCodes[group]).u8(data.length).add(data.bytes());
  }
}

export function* tableRows(table: Table) {
  let spanning: TableCell[] = [];
  for (const [index, row] of table.rows.entries()) {
    const cells = [...spanning, ...row.cells].sort((a, b) => a.colIndex - b.colIndex);
    if (!cells.length || cells.length > 63) throw new Error("DOC 每行须有 1 至 63 个单元格，请另存为 DOCX。");
    yield { index, cells, properties: rowProperties(table, index, row, cells) };
    spanning = cells.filter(cell => cell.rowIndex + cell.rowSpan > index + 1);
  }
}

function rowProperties(table: Table, index: number, row: TableRow, cells: TableCell[]): Uint8Array {
  const out = new Bytes().u16(0x5400).u16(choice(["left", "center", "right"], table.align));
  if (table.layout === "autofit") out.u16(0x3615).u8(1);
  const anchor = table.anchorSet;
  if (table.anchorType && anchor) {
    const horizontal = choice(["text", "margin", "page"], anchor.leftFrom);
    const vertical = choice(["margin", "page", "text"], anchor.topFrom === "paragraph" ? "text" : anchor.topFrom);
    const position = (value: number | undefined, align: string | undefined, labels: string[]) => {
      if (align && labels.includes(align)) return -4 * labels.indexOf(align);
      const encoded = Math.max(-31679, Math.min(31681, pxToTwip(value ?? 0) + 1));
      return encoded <= 0 && encoded % 4 === 0 && -encoded / 4 < labels.length ? encoded + 1 : encoded;
    };
    out.u16(0x360d).u8((horizontal << 6) | (vertical << 4));
    out.u16(0x940e).u16(position(anchor.left, anchor.leftAlign, ["left", "center", "right", "inside", "outside"]));
    out.u16(0x940f).u16(position(anchor.top, anchor.topAlign, ["inline", "top", "center", "bottom", "inside", "outside"]));
    const gaps = [anchor.distLeft, anchor.distTop, anchor.distRight, anchor.distBottom];
    gaps.forEach((value, i) => {
      if (value != null) out.u16([0x9410, 0x9411, 0x941e, 0x941f][i]).u16(Math.min(31680, Math.max(0, pxToTwip(value))));
    });
    if (anchor.allowOverlap === false) out.u16(0x3465).u8(1);
  }
  if (row.header) out.u16(0x3404).u8(1);
  if (row.keepOnPage) {
    out.u16(0x3403).u8(1);
    // Adding the modern flag to legacy-only rows changes Word's page breaks.
    if (!row.legacyKeepOnPageOnly) out.u16(0x3466).u8(1);
  }
  if (row.height && row.heightRule !== "auto") out.u16(0x9407).u16(pxToTwip(row.height) * (row.heightRule === "exact" ? -1 : 1));
  if (table.width?.type === "dxa") out.u16(0xf614).u8(3).u16(pxToTwip(table.width.value));
  if (table.width?.type === "pct") out.u16(0xf614).u8(2).u16(Math.round(table.width.value * 50));
  if (table.borders) {
    out.u16(0xd605).u8(24);
    for (const side of tableSides) border(out, table.borders[side]);
    out.u16(0xd613).u8(48);
    for (const side of tableSides) border(out, table.borders[side], true);
  }
  const defaults = { ...(table.cellMargin ?? DEFAULT_CELL_INSETS), ...row.cellMargin };
  const gap = pxToTwip(defaults.left);
  let edge = (table.indent?.type === "dxa" ? pxToTwip(table.indent.value) : 0) - gap;
  out.u16(0x9601).u16(edge).u16(0x9602).u16(gap);
  const def = new Bytes().u8(cells.length).u16(edge);
  const descriptors = new Bytes();
  // Store both the per-side color arrays and explicit BRC records. Some readers
  // use only the latter for colors outside the legacy indexed palette.
  const colors = cellSides.map(() => new Bytes());
  const hasColor = new Set<number>();
  const overrides = new Bytes();
  for (const [i, cell] of cells.entries()) {
    let width = 0;
    for (let col = cell.colIndex; col < cell.colIndex + cell.colSpan; col++) {
      width += Math.max(1, pxToTwip(table.columns[col]?.width || table.columnWidths[col] || 96));
    }
    edge += width;
    if (edge > 32767) throw new Error("表格宽度超出 DOC 限制，请另存为 DOCX。");
    def.u16(edge);
    const merge = cell.rowIndex < index ? 0x20 : cell.rowSpan > 1 ? 0x60 : 0;
    descriptors.u16(0x600 | merge | (choice(["top", "center", "bottom"], cell.vAlign) << 7)).u16(width);
    const outer = [cell.rowIndex === 0, i === 0, cell.rowIndex + cell.rowSpan >= table.rows.length, i === cells.length - 1];
    for (const [j, side] of cellSides.entries()) {
      const inherited = table.borders
        ? table.borders[outer[j] ? side : j % 2 ? "insideV" : "insideH"]
        : { type: "single", size: "4" };
      const value: TableBorder | undefined = cell.borders?.[side] ?? inherited;
      border(descriptors, value);
      if (value?.color) {
        hasColor.add(j);
        border(overrides.u16(0xd62f).u8(11).u8(i).u8(i + 1).u8(1 << j), value, true);
      }
      color(colors[j], value?.color);
    }
    for (let bit = 4; bit < borderSides.length; bit++) {
      const side = borderSides[bit];
      const diagonal = cell.borders?.[side] ?? table.borders?.[side];
      if (diagonal) border(overrides.u16(0xd62f).u8(11).u8(i).u8(i + 1).u8(1 << bit), diagonal, true);
    }
    if (cell.margin) padding(overrides, cell.margin, i);
    if (cell.hideMark) overrides.u16(0xd642).u8(3).u8(i).u8(i + 1).u8(1);
  }
  def.add(descriptors.bytes());
  out.u16(0xd608).u16(def.length + 1).add(def.bytes());
  fills(out, cells);
  for (const [j, data] of colors.entries()) {
    if (hasColor.has(j)) out.u16(0xd61a + j).u8(data.length).add(data.bytes());
  }
  padding(out, defaults);
  return out.add(overrides.bytes()).bytes();
}
