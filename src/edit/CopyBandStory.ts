import { Block } from "../model/block/Block";
import { Paragraph } from "../model/block/Paragraph";
import { Document } from "../model/document/Document";
import { Drawing } from "../model/inline/Drawing";
import { Table, TableCell, TableColumn, TableRow } from "../model/table/Table";

function copyTable(source: Table): Table {
  const { rows, columns, ...properties } = source;
  const table = Object.assign(new Table(), structuredClone(properties));
  table.columns = columns.map((column) => Object.assign(new TableColumn(), column));
  table.rows = rows.map(({ cells, ...row }) => Object.assign(new TableRow(), structuredClone(row), {
    cells: cells.map(({ document, ...cell }) => Object.assign(new TableCell(copyBandStory(document)), structuredClone(cell))),
  }));
  return table;
}

function copyDrawing(source: Drawing): Drawing {
  const { shape, ...properties } = source;
  const drawing = Object.assign(new Drawing(), structuredClone(properties));
  if (shape) {
    const { text, ...format } = shape;
    drawing.shape = { ...structuredClone(format), text: text && copyBandStory(text) };
  }
  return drawing;
}

/** Copy editable content while sharing the source document's style definitions. */
export function copyBandStory(source: Document): Document {
  const story = Object.assign(new Document(), source);
  const empty = new Document();
  story.paragraphs = empty.paragraphs;
  story.words = empty.words;
  story.anchors = [];
  for (const entry of source.paragraphs.toArray()) {
    const { id, blocks, table, lines, node, ...properties } = entry;
    const paragraph = Object.assign(new Paragraph(id), structuredClone(properties), { changed: true });
    paragraph.table = table && copyTable(table);
    paragraph.blocks = blocks.map(({ drawing, mathView, ...run }) => Object.assign(new Block(), structuredClone(run), {
      drawing: drawing && copyDrawing(drawing),
    }));
    story.addParagraph(paragraph);
  }
  return story;
}
