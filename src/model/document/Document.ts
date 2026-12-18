import { LinkedList } from "../list/LinkedList";
import { Paragraph } from "../block/Paragraph";
import { Word } from "../inline/Word";
import { StyleSheet } from "../style/StyleSheet";
import { Numbering } from "../style/Numbering";
import type { DocumentKind, HeaderFooterType } from "./DocumentKind";
import type { PlacedAnchor } from "../inline/PlacedAnchor";
import type { DocComment, DocNote } from "../review/Review";
import type { CitationSource, CitationStyle } from "../reference/Citation";
import { Section } from "./Section";

export interface DocProps {
  title?: string;
  language?: string;
  creator?: string;
  created?: Date;
  modified?: Date;
}

export type CharacterSpacingControl = "doNotCompress" | "compressPunctuation" | "compressPunctuationAndJapaneseKana";

export interface CompatibilitySetting { name: string; uri: string; value: string }

export class Document {
  kind: DocumentKind = "body";
  partName?: string;
  paragraphs = new LinkedList<Paragraph>();
  words = new LinkedList<Word>();
  styles = new StyleSheet();
  numbering = new Numbering();
  sections: Section[] = [];
  anchors: PlacedAnchor[] = [];
  adjustLineHeightInTable = false;
  compatibilitySettings: CompatibilitySetting[] = [];
  evenAndOddHeaders = false;
  mirrorMargins = false;
  gutterAtTop = false;
  trackRevisions = false;
  /** settings.xml 的 w:defaultTabStop，单位 twip。缺省按 Word 的 720。 */
  defaultTabStopTwip?: number;
  decimalSymbol?: string;
  balanceSpaceWidth?: boolean;
  characterSpacingControl?: CharacterSpacingControl;
  /** Word's East Asian punctuation kerning is independent of character compression. */
  kernPunctuation = false;
  /** 从 Word 导入的单元格使用专用字体回退，并限制行末标点悬挂。 */
  fitDocxCellPunctuation = false;
  hideEndCellMark = false;
  props: DocProps = {};
  fileName?: string;
  comments: DocComment[] = [];
  footnotes: DocNote[] = [];
  endnotes: DocNote[] = [];
  citationStyle: CitationStyle = "APA";
  citationSources: CitationSource[] = [];

  addParagraph(paragraph: Paragraph): void {
    paragraph.node = this.paragraphs.append(paragraph);
  }

  insertParagraphAfter(after: Paragraph, paragraph: Paragraph): void {
    if (!after.node) {
      this.addParagraph(paragraph);
      return;
    }
    paragraph.sectionIndex = after.attrs.endsSection && after.sectionIndex + 1 < this.sections.length
      ? after.sectionIndex + 1
      : after.sectionIndex;
    paragraph.node = this.paragraphs.insertAfter(after.node, paragraph);
  }

  insertParagraphBefore(before: Paragraph, paragraph: Paragraph): void {
    if (!before.node) {
      this.addParagraph(paragraph);
      return;
    }
    paragraph.sectionIndex = before.sectionIndex;
    paragraph.node = this.paragraphs.insertBefore(before.node, paragraph);
  }

  removeParagraph(paragraph: Paragraph): void {
    if (!paragraph.node) {
      return;
    }
    this.paragraphs.removeNode(paragraph.node);
    paragraph.node = null;
  }

  nextParagraphId(): number {
    let max = 0;
    this.paragraphs.each((node) => {
      max = Math.max(max, node.data.id);
    });
    return max + 1;
  }

  paragraphText(): string[] {
    return this.paragraphs.toArray().map((paragraph) => paragraph.getFullText());
  }

  lastSection(): Section | undefined {
    return this.sections.at(-1);
  }

  header(type: HeaderFooterType = "default"): Document | undefined {
    return this.lastSection()?.headers.get(type);
  }

  footer(type: HeaderFooterType = "default"): Document | undefined {
    return this.lastSection()?.footers.get(type);
  }
}
