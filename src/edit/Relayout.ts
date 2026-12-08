import type { Document } from "../model/document/Document";
import { textBoxGeometry } from "../model/graphic/TextBoxGeometry";
import type { Paragraph } from "../model/block/Paragraph";
import type { Table, TableCell } from "../model/table/Table";
import type { StoryEditor } from "../editor/StoryEditor";
import type { PageSetup } from "../render/page/PageSetup";
import { cellDocumentHeight, cellInsets } from "../layout/table/TableMetrics";
import { FallbackMeasurer } from "../layout/measure/FallbackMeasurer";
import { CanvasMeasurer } from "../layout/measure/CanvasMeasurer";
import type { ITextMeasurer } from "../layout/measure/ITextMeasurer";
import { StoryLayout } from "../layout/StoryLayout";
import { sectionGridPitch } from "../layout/line/FontGrid";
import { Draw } from "../render/canvas/Draw";
import type { StoryRef } from "../selection/StoryRef";
import type { EditImpact } from "./EditImpact";

export interface CellHost {
  table: Table;
  paragraph: Paragraph;
  parent: StoryRef;
}

export interface RelayoutHost {
  pageSetup: PageSetup;
  draw?: unknown;
  documentOf(story: StoryRef): Document | null;
  editorOf(story: StoryRef): StoryEditor | undefined;
  stories(): { story: StoryRef; document: Document }[];
  afterBodyLayout(pageCount: number): void;
  syncBandExtents?(): boolean;
}

export class Relayout {
  private readonly layout = new StoryLayout();

  constructor(private readonly host: RelayoutHost) {}

  layoutStory(story: StoryRef): void {
    const document = this.host.documentOf(story);
    const editor = this.host.editorOf(story);
    if (!document) {
      return;
    }
    const lines = this.layout.layout(document, editor ? editor.constraints() : this.constraints(story));
    if (editor) {
      editor.lines = lines;
    }
    if (story.slot === "body") {
      this.host.afterBodyLayout(editor?.pageCount() ?? 1);
    }
  }

  apply(impact: EditImpact): boolean {
    let story = impact.story;
    let dirty = [...impact.dirty];
    let bubbled = false;

    while (dirty.length) {
      if (story.slot === "cell" && story.cell.textDirection) {
        const host = this.findCellHost(story.cell);
        if (!host) break;
        story = host.parent;
        dirty = [host.paragraph];
        bubbled = true;
        continue;
      }
      const document = this.host.documentOf(story);
      if (!document) {
        break;
      }
      const previousCellHeight = story.slot === "cell" ? cellDocumentHeight(document) : undefined;
      const editor = this.host.editorOf(story);
      const previous = editor?.lines;
      const lines = this.layout.reflow(document, this.constraints(story), dirty, previous, story === impact.story ? impact.textAnchor : undefined);
      if (editor && lines === previous) {
        break;
      }
      if (editor) {
        editor.lines = lines;
      }
      if (story.slot !== "cell") {
        if (story.slot === "body") {
          this.host.afterBodyLayout(editor?.pageCount() ?? 1);
        } else if (this.host.syncBandExtents?.()) {
          this.relayoutBody();
        }
        break;
      }
      const host = this.findCellHost(story.cell);
      if (!host) {
        break;
      }
      const row = host.table.rows[story.cell.rowIndex];
      if (row?.heightRule === "exact"
        || (impact.structure === "none" && cellDocumentHeight(document) === previousCellHeight)) {
        break;
      }
      // 行高由同一行的所有单元格决定，不能用刚编辑的短单元格覆盖它。
      bubbled = true;
      host.paragraph.changed = true;
      story = host.parent;
      dirty = [host.paragraph];
    }
    return bubbled;
  }

  private relayoutBody(): void {
    const body = this.host.editorOf({ slot: "body" });
    const document = body?.document ?? this.host.documentOf({ slot: "body" });
    if (!body || !document) {
      return;
    }
    body.lines = this.layout.layout(document, this.constraints({ slot: "body" }));
    this.host.afterBodyLayout(body.pageCount());
  }

  findCellHost(cell: TableCell): CellHost | undefined {
    for (const entry of this.host.stories()) {
      const found = this.walkHost(entry.document, entry.story, cell);
      if (found) {
        return found;
      }
    }
    return undefined;
  }

  private walkHost(document: Document, story: StoryRef, cell: TableCell): CellHost | undefined {
    let found: CellHost | undefined;
    document.paragraphs.each((node) => {
      const table = node.data.table;
      if (!table) {
        return undefined;
      }
      if (table.rows.some((row) => row.cells.includes(cell))) {
        found = { table, paragraph: node.data, parent: story };
        return true;
      }
      for (const row of table.rows) {
        for (const nested of row.cells) {
          const inner = this.walkHost(nested.document, { slot: "cell", cell: nested }, cell);
          if (inner) {
            found = inner;
            return true;
          }
        }
      }
      return undefined;
    });
    return found;
  }

  constraints(story: StoryRef) {
    const measurer = this.measurer();
    const { balanceSpaceWidth, characterSpacingControl, defaultTabStopTwip, decimalSymbol } = this.host.pageSetup;
    if (story.slot === "textbox") {
      const drawing = story.block.drawing;
      return {
        contentWidth: drawing ? textBoxGeometry(drawing).width : 80,
        contentHeight: Number.POSITIVE_INFINITY,
        balanceSpaceWidth,
        characterSpacingControl,
        defaultTabStopTwip,
        decimalSymbol,
        measurer,
        paginate: false as const,
      };
    }
    if (story.slot === "cell") {
      const width = this.cellWidth(story.cell);
      const host = this.findCellHost(story.cell);
      const margin = cellInsets(host?.table, story.cell);
      let owner = host;
      while (owner?.parent.slot === "cell") {
        owner = this.findCellHost(owner.parent.cell);
      }
      const body = owner?.parent.slot === "body" ? this.host.documentOf(owner.parent) : null;
      const section = body?.sections[owner?.paragraph.sectionIndex ?? 0];
      const pitch = section ? sectionGridPitch(section) : this.host.pageSetup.linePitchPx;
      return {
        contentWidth: Math.max(20, width - margin.left - margin.right),
        contentHeight: Number.POSITIVE_INFINITY,
        linePitchPx: this.host.pageSetup.adjustLineHeightInTable ? pitch : undefined,
        adjustLineHeightInTable: this.host.pageSetup.adjustLineHeightInTable,
        balanceSpaceWidth,
        characterSpacingControl,
        defaultTabStopTwip,
        decimalSymbol,
        measurer,
        paginate: false as const,
      };
    }
    const editor = this.host.editorOf(story);
    if (editor) {
      return editor.constraints();
    }
    return {
      contentWidth: this.host.pageSetup.contentWidth,
      contentHeight: this.host.pageSetup.contentHeight,
      leftMargin: this.host.pageSetup.leftMargin,
      pageWidth: this.host.pageSetup.width,
      linePitchPx: this.host.pageSetup.linePitchPx,
      adjustLineHeightInTable: this.host.pageSetup.adjustLineHeightInTable,
      balanceSpaceWidth,
      characterSpacingControl,
      defaultTabStopTwip,
      decimalSymbol,
      measurer,
      paginate: story.slot === "body",
    };
  }

  private cellWidth(cell: TableCell): number {
    const host = this.findCellHost(cell);
    if (!host) {
      return this.host.pageSetup.contentWidth;
    }
    let width = 0;
    for (let i = 0; i < cell.colSpan; i += 1) {
      width += host.table.columnWidths[cell.colIndex + i] ?? 0;
    }
    return width || this.host.pageSetup.contentWidth;
  }

  private measurer(): ITextMeasurer {
    return this.host.draw instanceof Draw ? new CanvasMeasurer(this.host.draw) : new FallbackMeasurer();
  }
}
