import type { Block } from "../../model/block/Block";
import type { Paragraph } from "../../model/block/Paragraph";
import type { Document } from "../../model/document/Document";
import { Section } from "../../model/document/Section";
import { isPageNumberField } from "../../model/document/PageLabel";
import { isTocStart, outlineLevelOf, tocInstructionLevel, exportedTocPageLabel } from "../../model/toc/Toc";
import { blockField, fieldTypes, linkInstruction } from "./DocFields";
import { BookmarkWriter } from "./writer/BookmarkWriter";
import { DOC_TABLE } from "./BinaryWord";
import { HEADER_FOOTER_SLOTS } from "./DocSections";
import { Bytes } from "./writer/Bytes";
import { metadataFor } from "./DocMetadata";
import { writeCompound } from "./writer/CompoundWriter";
import { FormattingPages } from "./writer/FormattingPages";
import { FloatingPictures } from "./writer/FloatingPictures";
import { inlinePicture } from "./writer/InlinePicture";
import { choice, Properties, sectionProperties } from "./writer/Properties";
import { StyleWriter } from "./writer/StyleWriter";
import { RevisionWriter } from "./writer/RevisionWriter";
import { ReviewWriter } from "./writer/ReviewWriter";
import type { ReviewKind } from "./DocReview";
import { tableRows } from "./writer/TableRows";

const TEXT_START = 2048;
const SPECIAL = 0x0855;

class Fields {
  private positions = new Bytes();
  private records = new Bytes();

  mark(cp: number, char: number, flags: number) {
    this.positions.u32(cp);
    this.records.u8(char).u8(flags);
  }

  finish(end: number) {
    if (this.positions.length) return this.positions.u32(end).add(this.records.bytes()).bytes();
  }
}

export class DocWriter {
  write(document: Document): ArrayBuffer {
    return new ExportSession(document).write();
  }
}

/** One uncompressed UTF-16 piece. CPs count code units, FCs count stream bytes. */
class ExportSession {
  private word = new Bytes().zeros(TEXT_START);
  private table = new Bytes();
  private data = new Bytes();
  private chp = new FormattingPages(false);
  private pap = new FormattingPages(true);
  private props: Properties;
  private styles: StyleWriter;
  private sectionStarts = [0];
  private bookmarks = new BookmarkWriter();
  private fieldDepth = 0;
  private bodyFields = new Fields();
  private headerFields = new Fields();
  private revisions = new RevisionWriter();
  private review: ReviewWriter;
  private headerBase = 0;
  private inlineCount = 0;
  private floating = new FloatingPictures();

  constructor(private doc: Document) {
    this.props = new Properties(doc);
    this.styles = new StyleWriter(doc, this.props);
    this.review = new ReviewWriter(doc);
  }

  private get cp() { return (this.word.length - TEXT_START) / 2; }

  write(): ArrayBuffer {
    this.record(DOC_TABLE.styles, this.styles.write());
    this.word.set32(154, 0).set32(158, this.table.length);
    this.story(this.doc);
    const bodyLength = this.cp;
    // Word stores the stories consecutively. Header fields and anchors use local CPs.
    const footnoteLength = this.reviewStory("footnotes");
    this.headerBase = this.cp;
    const sections = this.sectionStarts.map((_, i) => this.doc.sections[i] ?? new Section());
    const headerLength = this.headers(sections);
    const commentLength = this.reviewStory("comments");
    const endnoteLength = this.reviewStory("endnotes");
    if (this.cp > bodyLength) this.paragraph(); // one final guard outside all stories
    const total = this.cp;
    this.bookmarks.write(total, (index, data) => this.record(index, data));
    this.review.writeReferences(bodyLength, total, (index, data) => this.record(index, data));
    const textEnd = this.word.length;

    // Word 2000 adds the table line-height compatibility setting to Dop.
    // FibBase keeps 0xC1. FibRgCswNew supplies the effective nFib.
    const adjustLineHeight = this.doc.adjustLineHeightInTable;
    // Word 2002 introduced the separate ATRDPost10 dates table.
    const pairs = commentLength ? 136 : adjustLineHeight ? 108 : 93;
    this.word.set16(0, 0xa5ec).set16(2, 0xc1).set16(6, 0x409).set16(10, this.inlineCount || this.floating.size ? 0x12f8 : 0x12f0)
      .set16(12, 0xbf).set32(24, TEXT_START).set32(28, textEnd)
      .set16(32, 14).set16(60, 0x409).set16(62, 22).set32(76, bodyLength).set32(80, footnoteLength)
      .set32(84, headerLength).set32(92, commentLength).set32(96, endnoteLength)
      .set16(152, pairs);
    if (pairs > 93) {
      const at = 154 + pairs * 8;
      this.word.set16(at, 2).set16(at + 2, commentLength ? 0x101 : 0xd9);
    }
    const sed = new Bytes();
    for (const start of this.sectionStarts) sed.u32(start);
    sed.u32(total);
    for (const section of sections) {
      const props = sectionProperties(section);
      sed.u16(0).u32(this.word.length).u16(0).u32(0xffffffff);
      this.word.u16(props.length).add(props);
    }
    this.record(DOC_TABLE.sections, sed.bytes());
    this.record(DOC_TABLE.characterPages, this.chp.write(this.word, TEXT_START));
    this.record(DOC_TABLE.paragraphPages, this.pap.write(this.word, TEXT_START));
    this.record(16, this.bodyFields.finish(total));
    this.record(17, this.headerFields.finish(headerLength + 2));
    const dop = new Bytes().zeros(commentLength ? 594 : adjustLineHeight ? 544 : 500).set16(0, Number(this.doc.evenAndOddHeaders))
      .set16(10, this.doc.defaultTabStopTwip || 720)
      .set16(90, Number(this.doc.kernPunctuation) | 2 * choice(["doNotCompress", "compressPunctuation", "compressPunctuationAndJapaneseKana"], this.doc.characterSpacingControl));
    if (commentLength && !adjustLineHeight) dop.set16(512, 0x08); // fDontAdjustLineHeightInTable
    const review = this.doc.trackRevisions || this.revisions.hasMarks || !!commentLength;
    dop.set16(6, (this.doc.mirrorMargins ? 0x20 : 0) | (review ? 0x1800 : 0))
      .set16(82, this.doc.gutterAtTop ? 0x8000 : 0);
    if (review) {
      this.record(DOC_TABLE.revisionAuthors, this.revisions.table(this.doc.comments));
      // DopBase.fRevMarking controls future changes independently of fRMView/fRMPrint.
      dop.set16(4, this.doc.trackRevisions ? 0x8000 : 0);
    }
    this.record(DOC_TABLE.settings, dop.bytes());
    this.record(DOC_TABLE.pieces, new Bytes().u8(2).u32(16).u32(0).u32(total).u16(0).u32(TEXT_START).u16(0).bytes());
    const lists = this.props.numbering();
    if (lists) {
      this.record(DOC_TABLE.listDefinitions, lists.definitions.bytes());
      // lcbPlfLst excludes the variable length LVLs that immediately follow it.
      this.table.add(lists.levels.bytes());
      this.record(DOC_TABLE.listOverrides, lists.overrides.bytes());
    }
    this.record(DOC_TABLE.fonts, this.props.fontTable());
    const art = this.floating.write(this.word, total, headerLength, this.inlineCount);
    if (art) {
      this.record(DOC_TABLE.bodyShapes, art.body);
      this.record(DOC_TABLE.headerShapes, art.headers);
      this.record(DOC_TABLE.drawings, art.drawings);
    }
    this.word.set32(64, this.word.length);
    return writeCompound(this.word.bytes(), this.table.bytes(), this.data.bytes(), metadataFor(this.doc));
  }

  private record(index: number, bytes?: Uint8Array) {
    if (!bytes?.length) return;
    const at = 154 + index * 8;
    this.word.set32(at, this.table.length).set32(at + 4, bytes.length);
    this.table.add(bytes);
  }

  private reviewStory(kind: ReviewKind): number {
    return this.review.writeText(kind, () => this.cp, (mark, text) => {
      if (mark) this.run(mark, new Bytes().u16(SPECIAL).u8(1));
      this.run(text.replace(/[\x00-\x08\x0a-\x1f\ufffe\uffff]/g, ""), new Bytes());
      this.paragraph();
    }, (index, data) => this.record(index, data));
  }

  private headers(sections: Section[]): number {
    const offsets = new Bytes().zeros(24); // six separator stories
    for (const section of sections) {
      for (const [kind, type] of HEADER_FOOTER_SLOTS) {
        offsets.u32(this.cp - this.headerBase);
        const story = (kind === "header" ? section.headers : section.footers).get(type);
        const inherited = kind === "header" ? section.inheritedHeaders : section.inheritedFooters;
        if (!story || inherited.has(type)) continue;
        this.story(story);
        this.paragraph(); // guard after each band
      }
    }
    if (this.cp === this.headerBase) return 0;
    offsets.u32(this.cp - this.headerBase);
    this.paragraph();
    const length = this.cp - this.headerBase;
    this.record(DOC_TABLE.headers, offsets.u32(length + 2).bytes());
    return length;
  }

  private story(story?: Document, depth = 0) {
    if (depth > 63) throw new Error("DOC 表格嵌套过深，请另存为 DOCX。");
    const paragraphs = story?.paragraphs.toArray() ?? [];
    for (const [i, p] of paragraphs.entries()) {
      const last = i === paragraphs.length - 1;
      if (p.table) {
        for (const row of tableRows(p.table)) {
          for (const cell of row.cells) this.story(cell.rowIndex === row.index ? cell.document : undefined, depth + 1);
          this.paragraph(undefined, depth + 1, true, row.properties);
        }
      } else {
        const section = story === this.doc && !last && p.attrs.endsSection && this.sectionStarts.length < this.doc.sections.length;
        const next = paragraphs[i + 1];
        const closesToc = !!p.toc && (p.toc.role === "end" || !next?.toc || isTocStart(next));
        this.paragraph(p, depth, last && !!depth, undefined, section, closesToc);
        if (section) this.sectionStarts.push(this.cp);
      }
    }
    if (!paragraphs.length || paragraphs.at(-1)?.table) this.paragraph(undefined, depth, !!depth);
  }

  private paragraph(p?: Paragraph, depth = 0, cellEnd = false, row?: Uint8Array, section = false, closesToc = false) {
    const attrs = p?.attrs ?? {};
    const outlineLevel = p && !attrs.outlineLevel ? outlineLevelOf(p, this.doc.styles) : undefined;
    const properties = this.styles.paragraph(outlineLevel ? { ...attrs, outlineLevel } : attrs, p?.toc?.level);
    if (depth) {
      properties.u16(0x2416).u8(1).u16(0x6649).u32(depth);
      if (depth > 1 && cellEnd) properties.u16(0x244b).u8(1);
      if (row) properties.u16(depth > 1 ? 0x244c : 0x2417).u8(1).add(row);
    }
    if (p) {
      const start = this.cp;
      this.paragraphFields(p, closesToc);
      if (!this.headerBase) this.bookmarks.add(p.bookmarks, start, this.cp);
    }
    const mark = section ? "\f" : cellEnd && depth === 1 ? "\x07" : "\r";
    this.run(mark, this.styles.run(p?.paragraphMarkStyle ?? p?.blocks.at(-1)?.style ?? p?.inheritedRunStyle ?? {}));
    this.pap.push(this.word.length, properties.bytes(), this.data);
  }

  private run(text: string, properties: Bytes) {
    if (!text) return;
    this.word.text(text);
    this.chp.push(this.word.length, properties.bytes(), this.data);
  }

  private paragraphFields(p: Paragraph, closesToc: boolean): void {
    const toc = p.toc;
    if (toc && isTocStart(p)) {
      const saved = p.tocHint?.instruction.split(/\s+PAGEREF\s+/i, 1)[0];
      const level = toc.maxLevel || 3;
      const instruction = saved && tocInstructionLevel(saved) === level && !/[\x00-\x1f]/.test(saved)
        ? saved : 'TOC \\o "1-' + level + '" \\h \\z \\u';
      this.beginField("TOC", instruction);
    }
    const entry = toc?.role === "entry" ? toc : undefined;
    const anchor = entry?.targetBookmark;
    const link = linkInstruction({ anchor });
    if (link) this.beginField("HYPERLINK", link);

    for (let i = 0; i < p.blocks.length;) {
      const field = blockField(p.blocks[i]);
      if (field) this.beginField(field.kind, field.instruction);
      const first = i;
      do {
        const block = p.blocks[i++];
        const start = this.cp;
        this.block(block, !!field && i === first + 1 && isPageNumberField(field.kind));
        if (block.commentIds?.length && !this.headerBase) this.review.range(block.commentIds, start, this.cp);
      } while (field && i < p.blocks.length && !p.blocks[i].startsField &&
               blockField(p.blocks[i])?.instruction === field.instruction);
      if (field) this.endField();
    }

    if (entry && !entry.omitPage) {
      const style = this.styles.run(entry.pageStyle ?? p.blocks.at(-1)?.style ?? {});
      this.run("\t", style);
      if (link) this.beginField("PAGEREF", "PAGEREF " + anchor + " \\h");
      this.run(exportedTocPageLabel(entry) || "1", style);
      if (link) this.endField();
    }
    if (link) this.endField();
    if (closesToc && this.fieldDepth) this.endField();
  }

  private beginField(kind: keyof typeof fieldTypes, instruction: string): void {
    this.fieldDepth++;
    this.marker(0x13, fieldTypes[kind]);
    this.run(" " + instruction + " ", new Bytes());
    this.marker(0x14, 0xff);
  }

  private endField(): void {
    this.fieldDepth--;
    this.marker(0x15, this.fieldDepth ? 0xc0 : 0x80); // fNested and fHasSep
  }

  private block(block: Block, defaultPage: boolean) {
    if (block.math || block.mathXml) {
      throw new Error("DOC 无法保留公式，请另存为 DOCX。");
    }
    const style = this.styles.run(block.style);
    if (block.revision) this.revisions.mark(style, block.revision);
    const reference = this.review.reference(block, this.cp);
    if (reference) {
      if (this.headerBase) throw new Error("DOC 只支持正文中的批注和注释，请另存为 DOCX。");
      this.run(reference, style.u16(SPECIAL).u8(1));
      return;
    }
    if (block.drawing) {
      if (block.drawing.position === "anchor") {
        this.floating.add(this.cp - this.headerBase, block.drawing, this.headerBase !== 0);
        this.run("\x08", style.u16(SPECIAL).u8(1));
        return;
      }
      if (block.drawing.docPicturePrefix) {
        this.run("/", this.styles.run(block.drawing.docPicturePrefix).u16(0x6a03).u32(0).u16(SPECIAL).u8(1));
      }
      const at = inlinePicture(this.data, block.drawing, ++this.inlineCount);
      this.run("\x01", style.u16(0x6a03).u32(at).u16(SPECIAL).u8(1));
      return;
    }
    const text = block.text.replace(/\r\n?|\n/g, "\x0b").replace(/[\x00-\x08\x0c-\x1f\ufffe\uffff]/g, "")
      .replace(/\u2011/g, "\x1e").replace(/\u00ad/g, "\x1f");
    this.run(text || (defaultPage ? "1" : ""), style);
    if (block.charType === "page") this.run("\f", style);
    if (block.charType === "column") this.run("\x0e", style);
  }

  private marker(char: number, flags: number) {
    const fields = this.headerBase ? this.headerFields : this.bodyFields;
    fields.mark(this.cp - this.headerBase, char, flags);
    this.run(String.fromCharCode(char), new Bytes().u16(SPECIAL).u8(1));
  }
}
