import type { RevisionMark } from "../../../model/review/Review";
import { encodeDttm } from "../DocDate";
import { revisionCodes } from "../DocRevisions";
import { Bytes } from "./Bytes";

export class RevisionWriter {
  private authors = new Map([["Unknown", 0]]);
  private sessions = new Map<string, number>();

  get hasMarks() { return this.sessions.size > 0; }

  private authorIndex(name = "Unknown"): number {
    name = name || "Unknown";
    const index = this.authors.get(name);
    if (index !== undefined) return index;
    if (this.authors.size > 0x7fff || name.length >= 0xffff) {
      throw new Error("修订作者信息超出 DOC 限制，请另存为 DOCX。");
    }
    const next = this.authors.size;
    this.authors.set(name, next);
    return next;
  }

  mark(properties: Bytes, revision: RevisionMark): void {
    const codes = revisionCodes[revision.kind];
    // Distinguish adjacent edits by one author within the same DTTM minute.
    const rsid = this.sessions.get(revision.id) ?? this.sessions.size + 1;
    this.sessions.set(revision.id, rsid);
    properties.u16(codes.flag).u8(1).u16(codes.author).u16(this.authorIndex(revision.author))
      .u16(codes.date).u32(encodeDttm(revision.date)).u16(codes.rsid).u32(rsid);
  }

  table(comments: readonly { author: string }[]): Uint8Array {
    for (const comment of comments) this.authorIndex(comment.author);
    const table = new Bytes().u16(0xffff).u16(this.authors.size).u16(0);
    for (const name of this.authors.keys()) table.u16(name.length).text(name);
    return table.bytes();
  }
}
