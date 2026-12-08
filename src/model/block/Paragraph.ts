import type { LinkedNode } from "../list/LinkedList";
import type { Line } from "../line/Line";
import type { Table } from "../table/Table";
import type { ParagraphAttrs } from "../style/ParagraphAttrs";
import type { RunStyle } from "../style/RunStyle";
import type { SectionBreak } from "../document/PageLabel";
import type { CoverTemplateId } from "../document/CoverPage";
import type { TocHint, TocMark } from "../toc/Toc";
import { Block } from "./Block";

export class Paragraph {
  attrs: ParagraphAttrs = {};
  blocks: Block[] = [];
  lines: Line[] = [];
  node: LinkedNode<Paragraph> | null = null;
  isTable = false;
  table?: Table;
  hasAnchor = false;
  inheritedRunStyle?: RunStyle;
  paragraphMarkStyle?: RunStyle;
  documentIndentFontSizePx?: number;
  changed = true;
  bookmarks: string[] = [];
  coverTemplate?: CoverTemplateId;
  sectionIndex = 0;
  /** 本段结束后换节；nextPage 会把后面的内容推到下一页。 */
  sectionBreak?: SectionBreak;
  toc?: TocMark;
  tocHint?: TocHint;
  bibliography?: { start: boolean; end: boolean };

  constructor(public id: number) {}

  addBlock(block: Block): void {
    this.blocks.push(block);
  }

  getFullText(): string {
    return this.blocks.map((block) => block.text).join("");
  }

  getNextParagraph(): Paragraph | undefined {
    return this.node?.next?.data;
  }

  getPreParagraph(): Paragraph | undefined {
    return this.node?.pre?.data;
  }
}
