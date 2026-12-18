import type { Block } from "../../../model/block/Block";
import type { Document } from "../../../model/document/Document";
import type { DocComment, DocNote } from "../../../model/review/Review";
import { DOC_TABLE } from "../BinaryWord";
import { encodeDttm } from "../DocDate";
import { reviewParts, type ReviewKind } from "../DocReview";
import { Bytes } from "./Bytes";

type RecordTable = (index: number, bytes: Uint8Array) => void;
interface Span { start: number; end: number }
interface Entry<T> { cp: number; note: T }

function invalidAnchor(): never {
  throw new Error("批注、脚注或尾注缺少有效的正文引用，请另存为 DOCX。");
}

/** Note tables follow the order of references in the body, not creation order. */
export class ReviewWriter {
  private pending;
  private spans = new Map<string, Span>();
  private comments: Entry<DocComment>[] = [];
  private footnotes: Entry<DocNote>[] = [];
  private endnotes: Entry<DocNote>[] = [];

  constructor(doc: Document) {
    this.pending = {
      comments: new Map(doc.comments.map(item => [item.id, item])),
      footnotes: new Map(doc.footnotes.map(item => [item.id, item])),
      endnotes: new Map(doc.endnotes.map(item => [item.id, item])),
    };
    for (const kind of Object.keys(reviewParts) as ReviewKind[]) {
      if (this.pending[kind].size !== doc[kind].length) invalidAnchor();
    }
  }

  reference(block: Block, cp: number): string | undefined {
    const add = <T>(id: string, pending: Map<string, T>, entries: Entry<T>[]) => {
      const note = pending.get(id);
      if (!note) invalidAnchor();
      entries.push({ cp, note });
      pending.delete(id);
    };
    if (block.commentRef != null) {
      add(block.commentRef, this.pending.comments, this.comments);
      return reviewParts.comments.mark;
    }
    if (block.footnoteId != null) {
      add(block.footnoteId, this.pending.footnotes, this.footnotes);
      return reviewParts.footnotes.mark;
    }
    if (block.endnoteId != null) {
      add(block.endnoteId, this.pending.endnotes, this.endnotes);
      return reviewParts.endnotes.mark;
    }
  }

  range(ids: string[], start: number, end: number) {
    if (start === end) return;
    for (const id of ids) {
      const span = this.spans.get(id);
      if (span) span.end = end;
      else this.spans.set(id, { start, end });
    }
  }

  writeText(kind: ReviewKind, position: () => number, paragraph: (mark: string, text: string) => void, record: RecordTable) {
    if (this.pending[kind].size) invalidAnchor();
    if (!this[kind].length) return 0;
    const base = position();
    const offsets = new Bytes();
    const part = reviewParts[kind];
    for (const { note } of this[kind]) {
      offsets.u32(position() - base);
      const lines = note.text.split(/\r\n?|\n/);
      lines.forEach((line, i) => paragraph(i ? "" : part.mark, (i || kind === "comments" ? "" : " ") + line));
    }
    offsets.u32(position() - base);
    paragraph("", ""); // story guard
    const length = position() - base;
    record(part.text, offsets.u32(length + 2).bytes());
    return length;
  }

  writeReferences(bodyLength: number, total: number, record: RecordTable) {
    for (const kind of ["footnotes", "endnotes"] as const) {
      if (!this[kind].length) continue;
      const refs = new Bytes();
      for (const { cp } of this[kind]) refs.u32(cp);
      refs.u32(total);
      for (const _ of this[kind]) refs.u16(1); // nonzero means automatic numbering
      record(reviewParts[kind].references, refs.bytes());
    }
    if (!this.comments.length) return;
    const refs = new Bytes(), records = new Bytes(), dates = new Bytes();
    const names = new Map<string, number>();
    const owners = new Bytes();
    const ranges: (Span & { tag: number })[] = [];
    for (const [i, { cp, note }] of this.comments.entries()) {
      const initials = note.initials ?? "";
      if (note.author.length > 55 || initials.length > 9 || (!names.has(note.author) && names.size >= 0x7fff)) {
        throw new Error("批注作者信息超出 DOC 限制，请另存为 DOCX。");
      }
      if (!names.has(note.author)) {
        names.set(note.author, names.size);
        owners.u16(note.author.length).text(note.author);
      }
      const span = this.spans.get(note.id);
      const tag = span ? i + 1 : 0xffffffff;
      if (span) ranges.push({ ...span, tag });
      refs.u32(cp);
      // ATRDPre10 uses a fixed-width initials buffer and an optional bookmark tag.
      records.u16(initials.length).text(initials).zeros(18 - 2 * initials.length)
        .u16(names.get(note.author)!).zeros(4).u32(tag);
      dates.u32(encodeDttm(note.date)).zeros(14);
    }
    record(reviewParts.comments.references, refs.u32(total).add(records.bytes()).bytes());
    record(DOC_TABLE.commentAuthors, owners.bytes());
    record(DOC_TABLE.commentDates, dates.bytes());
    if (!ranges.length) return;
    if (ranges.length > 0x3ffb) throw new Error("批注范围数量超出 DOC 限制，请另存为 DOCX。");
    // The start and end PLCs sort independently to allow nested and overlapping comments.
    const tags = new Bytes().u16(0xffff).u16(ranges.length).u16(10);
    const starts = new Bytes(), ends = new Bytes(), links = new Bytes();
    const indices = new Map<number, number>();
    ranges.sort((a, b) => a.end - b.end).forEach(({ tag, end }, index) => {
      ends.u32(end);
      indices.set(tag, index);
    });
    for (const { tag, start } of ranges.sort((a, b) => a.start - b.start)) {
      tags.u16(0).u16(0x100).u32(tag).u32(0xffffffff);
      starts.u32(start);
      links.u16(indices.get(tag)!).u16(0);
    }
    record(DOC_TABLE.commentBookmarks, tags.bytes());
    record(DOC_TABLE.commentStarts, starts.u32(bodyLength + 2).add(links.bytes()).bytes());
    record(DOC_TABLE.commentEnds, ends.u32(bodyLength + 2).bytes());
  }
}
