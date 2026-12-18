import type { Block } from "../../model/block/Block";
import type { DocComment, DocNote } from "../../model/review/Review";
import { BinaryWord, decodeText, DOC_TABLE, Plc, sliceBytes } from "./BinaryWord";
import { binaryView } from "./CompoundFile";
import { decodeDttm } from "./DocDate";

export type ReviewKind = "footnotes" | "comments" | "endnotes";
export const reviewParts = {
  footnotes: { references: 2, text: 3, mark: "\x02" },
  comments: { references: 4, text: 5, mark: "\x05" },
  endnotes: { references: 46, text: 47, mark: "\x02" },
} as const;

function authors(bytes: Uint8Array): string[] {
  const names: string[] = [];
  const view = binaryView(bytes);
  for (let at = 0; at < bytes.length;) {
    const length = view.getUint16(at, true) * 2;
    names.push(decodeText(sliceBytes(bytes, at + 2, length), 2));
    at += length + 2;
  }
  return names;
}

interface Range { start: number; end: number }

function bookmarks(binary: BinaryWord): Map<number, Range> {
  const tags = binaryView(binary.table(DOC_TABLE.commentBookmarks));
  const ranges = new Map<number, Range>();
  if (!tags.byteLength) return ranges;
  const starts = new Plc(binary.table(DOC_TABLE.commentStarts), 4);
  const ends = new Plc(binary.table(DOC_TABLE.commentEnds), 0);
  if (tags.getUint16(0, true) !== 0xffff || tags.getUint16(4, true) !== 10 ||
      tags.getUint16(2, true) !== starts.count || ends.count !== starts.count) return ranges;
  for (let i = 0; i < starts.count; i++) {
    const index = starts.record(i).getUint16(0, true);
    if (index >= ends.count) continue;
    const start = starts.position(i), end = ends.position(index);
    if (start < end && end <= binary.bodyLength) ranges.set(tags.getUint32(10 + 12 * i, true), { start, end });
  }
  return ranges;
}

interface Boundary { cp: number; id: string; opening: boolean }
type Reference = Pick<Block, "commentRef" | "footnoteId" | "endnoteId">;

/** Join story-relative note text to main-story references and comment ranges. */
export class DocReview {
  readonly comments: DocComment[] = [];
  readonly footnotes: DocNote[] = [];
  readonly endnotes: DocNote[] = [];
  readonly references = new Map<number, Reference>();
  private boundaries: Boundary[] = [];
  private active = new Set<string>();
  private cursor = 0;
  incomplete = false;

  constructor(binary: BinaryWord) {
    const headers = binary.bodyLength + binary.footnoteLength;
    const comments = headers + binary.headerLength;
    this.read(binary, "footnotes", binary.bodyLength, binary.footnoteLength);
    this.read(binary, "comments", comments, binary.commentLength);
    this.read(binary, "endnotes", comments + binary.commentLength, binary.endnoteLength);
    this.boundaries.sort((a, b) => a.cp - b.cp);
  }

  // The reader visits body runs in increasing CP order, including table cells.
  nextBoundary(cp: number): number {
    while (this.cursor < this.boundaries.length && this.boundaries[this.cursor].cp <= cp) {
      const { id, opening } = this.boundaries[this.cursor++];
      if (opening) this.active.add(id);
      else this.active.delete(id);
    }
    return this.boundaries[this.cursor]?.cp ?? Infinity;
  }

  mark(block: Block): void {
    if (this.active.size && !block.commentRef) block.commentIds = [...this.active];
  }

  private read(binary: BinaryWord, kind: ReviewKind, base: number, length: number) {
    if (!length) return;
    const part = reviewParts[kind];
    const isComment = kind === "comments";
    try {
      const refs = new Plc(binary.table(part.references), isComment ? 30 : 2);
      const text = new Plc(binary.table(part.text), 0);
      const names = isComment ? authors(binary.table(DOC_TABLE.commentAuthors)) : [];
      const extra = isComment ? binaryView(binary.table(DOC_TABLE.commentDates)) : undefined;
      let ranges = new Map<number, Range>();
      if (isComment) {
        try { ranges = bookmarks(binary); } catch { this.incomplete = true; }
      }
      if (text.count !== refs.count + 1) this.incomplete = true;
      for (let i = 0; i < refs.count && i < text.count; i++) {
        const cp = refs.position(i);
        const from = text.position(i), to = text.position(i + 1);
        if (cp >= binary.bodyLength || binary.text[cp] !== part.mark || from >= to || to > length ||
            this.references.has(cp) || (i > 0 && from < text.position(i - 1)) ||
            (!isComment && refs.record(i).getUint16(0, true) === 0)) {
          this.incomplete = true;
          continue;
        }
        const id = String(i + 1);
        const raw = binary.text.slice(base + from, base + to);
        if (/[\x01\x08\x13]/.test(raw) || raw.at(-1) !== "\r") this.incomplete = true;
        const content = raw.replace(/^[\x02\x05]/, "").replace(/\r$/, "")
          .replace(/[\r\x0b]/g, "\n").replace(/[\x00-\x08\x0c-\x1f]/g, "");
        if (!isComment) {
          this[kind].push({ id, text: content.replace(/^[ \t]/, "") });
          this.references.set(cp, kind === "footnotes" ? { footnoteId: id } : { endnoteId: id });
          continue;
        }
        const record = refs.record(i);
        const initials = decodeText(new Uint8Array(record.buffer, record.byteOffset + 2, Math.min(9, record.getUint16(0, true)) * 2), 2);
        const author = names[record.getUint16(20, true)];
        const tag = record.getUint32(26, true);
        const range = ranges.get(tag);
        if (range) {
          this.boundaries.push({ cp: range.start, id, opening: true }, { cp: range.end, id, opening: false });
        } else if (tag !== 0xffffffff) this.incomplete = true;
        if (author === undefined) this.incomplete = true;
        const date = extra && extra.byteLength >= i * 18 + 4 ? decodeDttm(extra.getUint32(i * 18, true)) : undefined;
        if (extra && extra.byteLength >= (i + 1) * 18 && extra.getUint32(i * 18 + 4, true)) this.incomplete = true;
        this.comments.push({ id, text: content, author: author ?? initials, initials: initials || undefined, date });
        this.references.set(cp, { commentRef: id });
      }
    } catch {
      // Optional review records must not prevent recovery of the body.
      this.incomplete = true;
    }
  }
}
