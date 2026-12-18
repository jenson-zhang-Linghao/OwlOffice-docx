import type { RevisionMark } from "../../model/review/Review";
import { BinaryWord, decodeText, DOC_TABLE, sliceBytes, type Sprm } from "./BinaryWord";
import { binaryView } from "./CompoundFile";
import { byteProperty, property } from "./DocStyles";
import { decodeDttm } from "./DocDate";

export const revisionCodes = {
  ins: { flag: 0x0801, author: 0x4804, date: 0x6805, rsid: 0x6816 },
  del: { flag: 0x0800, author: 0x4863, date: 0x6864, rsid: 0x6817 },
};

function enabled(properties: Sprm[], code: number): boolean {
  const value = byteProperty(properties, code);
  return value === 1 || value === 0x81;
}

export class DocRevisions {
  incomplete = false;
  private authors: string[] = [];
  private previous?: { end: number; rsid: number; mark: RevisionMark };
  private count = 0;

  constructor(binary: BinaryWord) {
    // SttbfRMark is an extended string table, separate from the comment owners.
    try {
      const bytes = binary.table(DOC_TABLE.revisionAuthors);
      if (!bytes.length) return;
      const view = binaryView(bytes);
      if (view.getUint16(0, true) !== 0xffff || view.getUint16(4, true) !== 0) {
        this.incomplete = true;
        return;
      }
      const count = view.getUint16(2, true);
      let at = 6;
      for (let i = 0; i < count; i++) {
        const size = view.getUint16(at, true) * 2;
        this.authors.push(decodeText(sliceBytes(bytes, at + 2, size), 2));
        at += 2 + size;
      }
    } catch {
      this.incomplete = true;
    }
  }

  checkParagraphMark(properties: Sprm[]): void {
    if (enabled(properties, revisionCodes.del.flag) || enabled(properties, revisionCodes.ins.flag)) {
      this.incomplete = true;
    }
  }

  read(properties: Sprm[], start: number, end: number): RevisionMark | undefined {
    const del = enabled(properties, revisionCodes.del.flag);
    const ins = enabled(properties, revisionCodes.ins.flag);
    // sprmCPropRMark describes a formatting change, not an insertion.
    const formatting = property(properties, 0xca89);
    if (formatting?.byteLength && formatting.getUint8(0)) this.incomplete = true;
    if (!del && !ins) return;
    if (del && ins) this.incomplete = true; // only one mark per block
    const kind = del ? "del" : "ins";
    const codes = revisionCodes[kind];
    const index = property(properties, codes.author)?.getInt16(0, true) ?? 0;
    const author = this.authors[index];
    if (index !== 0 && author === undefined) this.incomplete = true;
    const date = decodeDttm(property(properties, codes.date)?.getUint32(0, true) ?? 0);
    const rsid = property(properties, codes.rsid)?.getUint32(0, true) ?? 0;
    // A single edit can span multiple formatting runs and comment boundaries.
    const prev = this.previous;
    if (prev?.end === start && prev.rsid === rsid && prev.mark.kind === kind &&
        prev.mark.author === author && prev.mark.date === date) {
      prev.end = end;
      return prev.mark;
    }
    const mark: RevisionMark = { kind, author, date, id: String(++this.count) };
    this.previous = { end, rsid, mark };
    return mark;
  }
}
