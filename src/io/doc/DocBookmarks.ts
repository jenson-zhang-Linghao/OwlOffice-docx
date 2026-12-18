import type { Paragraph } from "../../model/block/Paragraph";
import { BinaryWord, decodeText, DOC_TABLE, Plc, sliceBytes } from "./BinaryWord";
import { binaryView } from "./CompoundFile";

// Map main-story character positions to the paragraph anchors used by the editor.
export class DocBookmarks {
  incomplete = false;
  private entries: { start: number; name: string }[] = [];
  private next = 0;

  constructor(binary: BinaryWord) {
    try {
      const names = binary.table(DOC_TABLE.bookmarkNames);
      if (!names.length) return;
      const view = binaryView(names);
      const starts = new Plc(binary.table(DOC_TABLE.bookmarkStarts), 4);
      const ends = new Plc(binary.table(DOC_TABLE.bookmarkEnds), 0);
      if (view.getUint16(0, true) !== 0xffff || view.getUint16(4, true) !== 0 ||
          view.getUint16(2, true) !== starts.count || starts.count !== ends.count || starts.count > 0x3ffb) {
        this.incomplete = true;
        return;
      }
      let at = 6;
      for (let i = 0; i < starts.count; i++) {
        const size = view.getUint16(at, true) * 2;
        const name = decodeText(sliceBytes(names, at + 2, size), 2);
        at += 2 + size;
        const start = starts.position(i);
        const index = starts.record(i).getUint16(0, true);
        if (!name || index >= ends.count || ends.position(index) < start || ends.position(index) > binary.bodyLength) {
          this.incomplete = true;
          continue;
        }
        this.entries.push({ start, name });
      }
    } catch {
      this.incomplete = true;
    }
  }

  attach(paragraph: Paragraph, start: number, end: number): void {
    while (this.next < this.entries.length && this.entries[this.next].start <= end) {
      const entry = this.entries[this.next++];
      if (entry.start >= start) paragraph.bookmarks.push(entry.name);
    }
  }
}
