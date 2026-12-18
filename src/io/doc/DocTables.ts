import { Document } from "../../model/document/Document";
import { Block } from "../../model/block/Block";
import { Paragraph } from "../../model/block/Paragraph";
import { Table, TableCell, TableColumn, TableRow, type TableBorders } from "../../model/table/Table";
import { twipToPx } from "../../shared/units";
import type { Sprm } from "./BinaryWord";
import { rangeIndex } from "./BinaryWord";
import { cellSides, readBorders, readRowFormat } from "./DocTableFormat";
import { byteProperty, property } from "./DocStyles";

type CellAlignment = TableCell["vAlign"];
const CELL_ALIGNMENT: CellAlignment[] = ["top", "center", "bottom"];

interface RowData extends ReturnType<typeof readRowFormat> {
  cells: Document[];
  properties: Sprm[];
  edges: number[];
  cellFlags: number[];
  cellBorders: (TableBorders | undefined)[];
}

export function createCellStory(parent: Document): Document {
  const document = new Document();
  document.kind = "cell";
  document.fitDocxCellPunctuation = true;
  document.styles = parent.styles;
  document.numbering = parent.numbering;
  return document;
}

function fillEmptyCell(cell: Document): void {
  if (cell.paragraphs.head) return;
  const paragraph = new Paragraph(1);
  paragraph.addBlock(new Block());
  cell.addParagraph(paragraph);
}

function rowData(cells: Document[], properties: Sprm[]): RowData {
  const definition = property(properties, 0xd608);
  const count = definition && definition.byteLength >= 3 ? definition.getUint8(0) : 0;
  const bordersAt = 1 + (count + 1) * 2;
  const edges: number[] = [];
  const cellFlags: number[] = [];
  const cellBorders: (TableBorders | undefined)[] = [];
  if (count > 0 && count <= 63 && definition && bordersAt <= definition.byteLength) {
    const origin = definition.getInt16(1, true);
    edges.push(0);
    for (let i = 0; i < count; i++) {
      const edge = definition.getInt16(3 + i * 2, true) - origin;
      edges.push(Math.max(edges[i] + 1, edge));
      const descriptor = bordersAt + i * 20;
      if (descriptor + 20 <= definition.byteLength) {
        cellFlags[i] = definition.getUint16(descriptor, true);
        cellBorders[i] = readBorders(definition, descriptor + 4, 4, false);
      }
    }
  }
  if (edges.length === 0) edges.push(0);
  while (edges.length <= cells.length) edges.push(edges[edges.length - 1] + 1440);
  for (const { code, operand } of properties) {
    if (code === 0xd62b && operand.byteLength === 2) {
      const index = operand.getUint8(0);
      cellFlags[index] = ((cellFlags[index] ?? 0) & ~0x60) | ((operand.getUint8(1) & 3) << 5);
    }
    if (code === 0xd62c && operand.byteLength === 3) {
      for (let i = operand.getUint8(0); i < operand.getUint8(1); i++) {
        cellFlags[i] = ((cellFlags[i] ?? 0) & ~0x180) | ((operand.getUint8(2) & 3) << 7);
      }
    }
  }
  return { cells, properties, edges, cellFlags, cellBorders, ...readRowFormat(properties, edges.length - 1, cellBorders) };
}

export class DocTable {
  private rows: RowData[] = [];
  private cells: Document[] = [];
  private cell?: Document;

  constructor(readonly parent: Document, private readonly paragraph: Paragraph) {}

  activeCell(): Document {
    return this.cell ??= createCellStory(this.parent);
  }

  endCell(): void {
    this.cells.push(this.activeCell());
    this.cell = undefined;
  }

  endRow(properties: Sprm[]): void {
    if (this.cell) this.endCell();
    const row = rowData(this.cells, properties);
    while (row.cells.length + 1 < row.edges.length) row.cells.push(createCellStory(this.parent));
    if (row.cells.length) this.rows.push(row);
    this.cells = [];
  }

  finish(): void {
    if (this.cell || this.cells.length) this.endRow([]);
    if (!this.rows.length) return;
    const table = new Table();
    // DOC stores margins per row. Use the most frequent value on each side
    // as the table default so a custom header does not override the body.
    table.cellMargin = { ...this.rows[0].defaults };
    for (const side of cellSides) {
      const frequencies = new Map<number, number>();
      for (const { defaults } of this.rows) {
        const value = defaults[side];
        frequencies.set(value, (frequencies.get(value) ?? 0) + 1);
      }
      for (const [value, count] of frequencies) {
        if (count > frequencies.get(table.cellMargin[side])!) table.cellMargin[side] = value;
      }
    }
    const firstProperties = this.rows[0].properties;
    table.layout = byteProperty(firstProperties, 0x3615) === 1 ? "autofit" : "fixed";
    const pc = byteProperty(firstProperties, 0x360d) ?? 0;
    const x = property(firstProperties, 0x940e)?.getInt16(0, true) ?? 0;
    const y = property(firstProperties, 0x940f)?.getInt16(0, true) ?? 0;
    if (y !== 0 && (pc >> 6) !== 3 && ((pc >> 4) & 3) !== 3) {
      const leftAlign = ["left", "center", "right", "inside", "outside"][-x / 4];
      const topAlign = ["", "top", "center", "bottom", "inside", "outside"][-y / 4];
      const gap = (code: number) => twipToPx(property(firstProperties, code)?.getUint16(0, true) ?? 0);
      table.anchorType = "relative";
      table.anchorSet = {
        leftFrom: ["text", "margin", "page"][pc >> 6],
        topFrom: ["margin", "page", "text"][(pc >> 4) & 3],
        leftAlign, topAlign,
        left: leftAlign ? undefined : twipToPx(x - 1),
        top: topAlign ? undefined : twipToPx(y - 1),
        distLeft: gap(0x9410), distTop: gap(0x9411), distRight: gap(0x941e), distBottom: gap(0x941f),
        allowOverlap: byteProperty(firstProperties, 0x3465) !== 1,
      };
      this.paragraph.hasAnchor = true;
    }
    const legacyAlignment = property(firstProperties, 0x5400);
    const alignment = property(firstProperties, 0x548a) ?? legacyAlignment;
    if (alignment && alignment.byteLength >= 2) {
      table.align = ["left", "center", "right"][alignment.getUint16(0, true)];
    }
    const preferred = property(firstProperties, 0xf614);
    if (preferred && preferred.byteLength >= 3) {
      const type = preferred.getUint8(0);
      const width = preferred.getUint16(1, true);
      if (type === 2 && width > 0) {
        table.width = { type: "pct", value: width / 50 };
      } else if (type === 3 && width > 0) {
        table.width = { type: "dxa", value: twipToPx(width) };
      }
    }
    const modernBorders = property(firstProperties, 0xd613);
    const legacyBorders = property(firstProperties, 0xd605);
    if (modernBorders) table.borders = readBorders(modernBorders, 0, 6, true);
    else if (legacyBorders) table.borders = readBorders(legacyBorders, 0, 6, false);
    const left = property(firstProperties, 0x9601)?.getInt16(0, true);
    const gap = property(firstProperties, 0x9602)?.getInt16(0, true);
    if (left !== undefined) table.indent = { type: "dxa", value: twipToPx(left + (gap ?? 0)) };
    const grid = [...new Set(this.rows.flatMap(({ edges }) => edges))].sort((a, b) => a - b);
    let merges = new Map<string, TableCell>();
    for (let i = 1; i < grid.length; i++) {
      const column = new TableColumn();
      column.width = twipToPx(grid[i] - grid[i - 1]);
      table.columns.push(column);
      table.columnWidths.push(column.width);
    }
    for (const [rowIndex, data] of this.rows.entries()) {
      const row = new TableRow();
      for (const side of cellSides) {
        if (data.defaults[side] !== table.cellMargin[side]) (row.cellMargin ??= {})[side] = data.defaults[side];
      }
      const nextMerges = new Map<string, TableCell>();
      const height = property(data.properties, 0x9407)?.getInt16(0, true) ?? 0;
      row.height = twipToPx(Math.abs(height));
      row.heightRule = height < 0 ? "exact" : height > 0 ? "atLeast" : "auto";
      row.header = byteProperty(data.properties, 0x3404) === 1;
      const cantSplit = byteProperty(data.properties, 0x3466);
      row.keepOnPage = (cantSplit ?? byteProperty(data.properties, 0x3403)) === 1;
      row.legacyKeepOnPageOnly = row.keepOnPage && cantSplit == null;
      for (const [index, story] of data.cells.entries()) {
        const start = rangeIndex(grid.length, (i) => grid[i], data.edges[index]);
        const end = rangeIndex(grid.length, (i) => grid[i], data.edges[index + 1]);
        const mergeKey = `${start}:${end}`;
        const flags = data.cellFlags[index] ?? 0;
        const previous = merges.get(mergeKey);
        if (previous && (flags & 0x60) === 0x20 && !story.paragraphs.toArray().some((p) => p.isTable || p.getFullText() || p.blocks.some((b) => b.isDrawing))) {
          previous.rowSpan++;
          const bottom = data.cellBorders[index]?.bottom;
          if (bottom) (previous.borders ??= {}).bottom = bottom;
          nextMerges.set(mergeKey, previous);
          continue;
        }
        fillEmptyCell(story);
        const cell = new TableCell(story);
        cell.rowIndex = rowIndex;
        cell.colIndex = start;
        cell.colSpan = end - start;
        cell.vAlign = CELL_ALIGNMENT[(flags >>> 7) & 3];
        cell.borders = data.cellBorders[index];
        cell.fill = data.fills[index];
        cell.margin = data.margins[index];
        cell.hideMark = data.hideMarks[index];
        story.hideEndCellMark = !!cell.hideMark;
        if ((flags & 0x60) === 0x60) nextMerges.set(mergeKey, cell);
        row.cells.push(cell);
      }
      table.rows.push(row);
      merges = nextMerges;
    }
    this.paragraph.isTable = true;
    this.paragraph.table = table;
    this.parent.addParagraph(this.paragraph);
  }
}
