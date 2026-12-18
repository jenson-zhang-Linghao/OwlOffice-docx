import type { Document, DocProps } from "../../model/document/Document";
import { binaryView, type CompoundFile } from "./CompoundFile";
import { Bytes } from "./writer/Bytes";

export const SUMMARY = "\x05SummaryInformation";
export const DOCUMENT_SUMMARY = "\x05DocumentSummaryInformation";
export interface PropertyStreams {
  summary?: Uint8Array;
  documentSummary?: Uint8Array;
}

// Keep the original property sets out of history snapshots and other documents.
// Never copy arbitrary storage trees, macros or streams with old text offsets.
const sources = new WeakMap<Document, { streams: PropertyStreams; warnings: string[] }>();
const summaryId = Uint8Array.of(0xe0, 0x85, 0x9f, 0xf2, 0xf9, 0x4f, 0x68, 0x10, 0xab, 0x91, 8, 0, 0x2b, 0x27, 0xb3, 0xd9);
const documentId = Uint8Array.of(2, 0xd5, 0xcd, 0xd5, 0x9c, 0x2e, 0x1b, 0x10, 0x93, 0x97, 8, 0, 0x2b, 0x2c, 0xf9, 0xae);
const epoch = 11644473600000n;

// A DocumentSummaryInformation stream may contain a second, user-defined set.
function propertySet(bytes: Uint8Array, id: Uint8Array): DataView | undefined {
  const v = binaryView(bytes);
  if (bytes.length < 48 || v.getUint16(0, true) !== 0xfffe || !id.every((x, i) => x === bytes[28 + i])) return;
  const count = v.getUint32(24, true);
  if (count !== 1 && !(count === 2 && id === documentId)) return;
  let start = 28 + 20 * count;
  let first: DataView | undefined;
  for (let i = 0; i < count; i++) {
    const at = v.getUint32(44 + 20 * i, true);
    if (at < start || at + 8 > bytes.length) return;
    const size = v.getUint32(at, true);
    const fields = v.getUint32(at + 4, true);
    if (at + size > bytes.length || 8 + fields * 8 > size) return;
    for (let j = 0; j < fields; j++) {
      const offset = v.getUint32(at + 12 + 8 * j, true);
      if (offset < 8 + fields * 8 || offset + 4 > size) return;
    }
    first ??= binaryView(bytes.subarray(at, at + size));
    start = at + size;
  }
  return first;
}

function summaryProps(set: DataView): DocProps {
  const props: DocProps = {};
  const offsets = new Map<number, number>();
  for (let i = 0; i < set.getUint32(4, true); i++) {
    const id = set.getUint32(8 + 8 * i, true);
    if ([1, 2, 4, 12, 13].includes(id)) offsets.set(id, set.getUint32(12 + 8 * i, true));
  }
  const cp = offsets.get(1);
  const page = cp && cp + 6 <= set.byteLength ? set.getUint16(cp + 4, true) : 1252;
  const encodings: Record<number, string> = { 936: "gbk", 950: "big5", 932: "shift_jis", 1200: "utf-16le", 65001: "utf-8" };
  for (const [id, at] of offsets) {
    const type = set.getUint32(at, true);
    if ((id === 2 || id === 4) && (type === 30 || type === 31) && at + 8 <= set.byteLength) {
      const length = set.getUint32(at + 4, true) * (type === 31 ? 2 : 1);
      if (!length || at + 8 + length > set.byteLength) continue;
      const bytes = new Uint8Array(set.buffer, set.byteOffset + at + 8, length);
      try {
        const encoding = type === 31 ? "utf-16le" : encodings[page] ?? "windows-" + page;
        const text = new TextDecoder(encoding).decode(bytes).replace(/\0+$/, "");
        if (text) props[id === 2 ? "title" : "creator"] = text;
      } catch { /* Keep unsupported code pages in the original stream. */ }
    } else if ((id === 12 || id === 13) && type === 64 && at + 12 <= set.byteLength) {
      const ticks = set.getBigUint64(at + 4, true);
      if (ticks) props[id === 12 ? "created" : "modified"] = new Date(Number(ticks / 10000n - epoch));
    }
  }
  return props;
}

export function readMetadata(file: CompoundFile, doc: Document, warnings: Set<string>) {
  const streams: PropertyStreams = {};
  for (const [name, key, id] of [[SUMMARY, "summary", summaryId], [DOCUMENT_SUMMARY, "documentSummary", documentId]] as const) {
    if (!file.has(name)) continue;
    try {
      const bytes = file.read(name);
      const set = bytes && propertySet(bytes, id);
      if (set) {
        streams[key] = bytes;
        if (key === "summary") doc.props = summaryProps(set);
        continue;
      }
    } catch { /* A damaged optional stream must not prevent editing the body. */ }
    warnings.add("部分文档属性");
  }
  if (file.has("Macros") || file.has("VBA") || file.has("_VBA_PROJECT_CUR")) warnings.add("宏");
  sources.set(doc, { streams, warnings: [...warnings] });
}

export function importWarnings(doc: Document): readonly string[] {
  return sources.get(doc)?.warnings ?? [];
}

export function metadataFor(doc: Document): PropertyStreams {
  const original = sources.get(doc)?.streams;
  if (original?.summary) return original;
  const fields = new Map<number, Bytes>([[1, new Bytes().u32(2).u16(1200).u16(0)]]);
  const { title, creator, created, modified } = doc.props;
  for (const [id, text] of [[2, title], [4, creator]] as const) {
    if (text) fields.set(id, new Bytes().u32(31).u32(text.length + 1).text(text).u16(0).align(4));
  }
  for (const [id, date] of [[12, created], [13, modified]] as const) {
    if (!date || !Number.isFinite(date.getTime())) continue;
    const ticks = (BigInt(date.getTime()) + epoch) * 10000n;
    if (ticks > 0 && ticks <= 0xffffffffffffffffn) {
      fields.set(id, new Bytes().u32(64).u32(Number(ticks & 0xffffffffn)).u32(Number(ticks >> 32n)));
    }
  }
  if (fields.size === 1) return original ?? {};
  const set = new Bytes().u32(0).u32(fields.size).zeros(fields.size * 8);
  let at = 8;
  for (const [id, value] of fields) {
    set.set32(at, id).set32(at + 4, set.length).add(value.bytes());
    at += 8;
  }
  const summary = new Bytes().u16(0xfffe).u16(0).u32(0x20006).zeros(16).u32(1).add(summaryId).u32(48)
    .add(set.set32(0, set.length).bytes()).bytes();
  return { ...original, summary };
}
