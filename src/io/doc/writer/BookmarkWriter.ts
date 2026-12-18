import { DOC_TABLE } from "../BinaryWord";
import { Bytes } from "./Bytes";

export class BookmarkWriter {
  private ranges = new Map<string, { start: number; end: number }>();

  add(names: string[], start: number, end: number): void {
    for (const name of names) {
      if (!name || name.length >= 40 || this.ranges.has(name) || this.ranges.size >= 0x3ffb) {
        throw new Error("书签名称重复或超出 DOC 限制，请另存为 DOCX。");
      }
      this.ranges.set(name, { start, end });
    }
  }

  write(total: number, record: (index: number, data: Uint8Array) => void): void {
    if (!this.ranges.size) return;
    const names = new Bytes().u16(0xffff).u16(this.ranges.size).u16(0);
    const starts = new Bytes(), ends = new Bytes(), links = new Bytes();
    // Paragraph ranges are emitted in document order, so both PLCs have the same ordering.
    let index = 0;
    for (const [name, { start, end }] of this.ranges) {
      names.u16(name.length).text(name);
      starts.u32(start);
      ends.u32(end);
      links.u16(index++).u16(0);
    }
    record(DOC_TABLE.bookmarkNames, names.bytes());
    record(DOC_TABLE.bookmarkStarts, starts.u32(total + 1).add(links.bytes()).bytes());
    record(DOC_TABLE.bookmarkEnds, ends.u32(total + 1).bytes());
  }
}
