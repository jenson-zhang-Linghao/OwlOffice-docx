import { binaryView, CompoundFile } from "./CompoundFile";

// The fc/lcb ordinals in FibRgFcLcb97 are shared by later versions of the FIB.
export const DOC_TABLE = {
  styles: 1, sections: 6, headers: 11, characterPages: 12, paragraphPages: 13,
  fonts: 15, bookmarkNames: 21, bookmarkStarts: 22, bookmarkEnds: 23, settings: 31, pieces: 33, commentAuthors: 36, commentBookmarks: 37,
  bodyShapes: 40, headerShapes: 41, commentStarts: 42, commentEnds: 43, drawings: 50,
  revisionAuthors: 51, listDefinitions: 73, listOverrides: 74, commentDates: 112,
} as const;

const FILE_VERSIONS = new Set([0x00c1, 0x00d9, 0x0101, 0x010c, 0x0112]);
const COMPRESSED_MAP: Readonly<Record<number, string>> = {
  0x82: "‚", 0x83: "ƒ", 0x84: "„", 0x85: "…", 0x86: "†", 0x87: "‡", 0x88: "ˆ",
  0x89: "‰", 0x8a: "Š", 0x8b: "‹", 0x8c: "Œ", 0x91: "‘", 0x92: "’", 0x93: "“",
  0x94: "”", 0x95: "•", 0x96: "–", 0x97: "—", 0x98: "˜", 0x99: "™", 0x9a: "š",
  0x9b: "›", 0x9c: "œ", 0x9f: "Ÿ",
};

export function sliceBytes(bytes: Uint8Array, start: number, size: number): Uint8Array {
  if (start < 0 || size < 0 || start + size > bytes.length) throw new Error(".doc 数据记录越界");
  return bytes.subarray(start, start + size);
}

export function rangeIndex(length: number, at: (index: number) => number, value: number): number {
  let low = 0;
  let high = length;
  while (low < high) {
    const mid = (low + high) >>> 1;
    if (at(mid) <= value) low = mid + 1;
    else high = mid;
  }
  return low - 1;
}

export class Plc {
  readonly count: number;
  private readonly view: DataView;

  constructor(private readonly bytes: Uint8Array, private readonly recordSize: number) {
    this.view = binaryView(bytes);
    this.count = (bytes.length - 4) / (4 + recordSize);
    if (!Number.isInteger(this.count) || this.count < 0) throw new Error(".doc 位置表长度无效");
  }

  position(index: number): number {
    return this.view.getUint32(index * 4, true);
  }

  record(index: number): DataView {
    return binaryView(sliceBytes(this.bytes, (this.count + 1) * 4 + index * this.recordSize, this.recordSize));
  }

  find(position: number): number {
    const index = rangeIndex(this.count + 1, (i) => this.position(i), position);
    return index < this.count ? index : -1;
  }
}

export interface Sprm {
  code: number;
  operand: DataView;
}

const OPERAND_LENGTHS = [1, 1, 2, 4, 2, 2, 0, 3];

export function readSprms(bytes: Uint8Array): Sprm[] {
  const view = binaryView(bytes);
  const result: Sprm[] = [];
  let offset = 0;
  while (offset + 2 <= bytes.length) {
    const code = view.getUint16(offset, true);
    offset += 2;
    let size = OPERAND_LENGTHS[code >>> 13];
    if (size === 0) {
      if (code === 0xd608) {
        if (offset + 2 > bytes.length) break;
        size = view.getUint16(offset, true) - 1;
        offset += 2;
      } else {
        if (offset === bytes.length) break;
        size = bytes[offset++];
        if (code === 0xc615 && size === 255) {
          if (offset === bytes.length) break;
          const addCount = offset + 1 + bytes[offset] * 4;
          if (addCount >= bytes.length) break;
          size = addCount + 1 + bytes[addCount] * 3 - offset;
        }
      }
    }
    if (size < 0 || offset + size > bytes.length) break;
    result.push({ code, operand: binaryView(bytes.subarray(offset, offset + size)) });
    offset += size;
  }
  return result;
}

interface Piece {
  start: number;
  end: number;
  offset: number;
  width: number;
  properties: Sprm[];
}

interface PropertyRun {
  end: number;
  bytes: Uint8Array;
}

const EMPTY = new Uint8Array();

class FormattingPages {
  private readonly plc?: Plc;
  private readonly cache = new Map<number, PropertyRun>();

  constructor(
    private readonly stream: Uint8Array,
    plcBytes: Uint8Array,
    private readonly paragraph: boolean,
  ) {
    if (plcBytes.length) this.plc = new Plc(plcBytes, 4);
  }

  at(fc: number): PropertyRun {
    const index = this.plc?.find(fc) ?? -1;
    if (index < 0 || !this.plc) {
      const next = this.plc?.position(0) ?? Infinity;
      return { end: fc < next ? next : Infinity, bytes: EMPTY };
    }
    const pageOffset = (this.plc.record(index).getUint32(0, true) & 0x003fffff) * 512;
    const page = sliceBytes(this.stream, pageOffset, 512);
    const view = binaryView(page);
    const count = page[511];
    const step = this.paragraph ? 13 : 1;
    const offsets = (count + 1) * 4;
    if (offsets + count * step > 511) throw new Error(".doc 格式页索引无效");
    const run = rangeIndex(count + 1, (i) => view.getUint32(i * 4, true), fc);
    if (run < 0 || run >= count) return { end: this.plc.position(index + 1), bytes: EMPTY };
    const key = pageOffset + run;
    const cached = this.cache.get(key);
    if (cached) return cached;
    let offset = page[offsets + run * step] * 2;
    let bytes: Uint8Array = EMPTY;
    if (offset) {
      if (offset < offsets + count * step) throw new Error(".doc 格式页记录无效");
      let size = page[offset++];
      if (this.paragraph) size = size === 0 ? (page[offset++] ?? 0) * 2 : size * 2 - 1;
      bytes = sliceBytes(page.subarray(0, 511), offset, size);
    }
    const entry = { end: view.getUint32((run + 1) * 4, true), bytes };
    this.cache.set(key, entry);
    return entry;
  }
}

export class BinaryWord {
  readonly word: Uint8Array;
  readonly data: Uint8Array;
  readonly text: string;
  readonly bodyLength: number;
  readonly footnoteLength: number;
  readonly headerLength: number;
  readonly commentLength: number;
  readonly endnoteLength: number;
  readonly hasTextBoxes: boolean;
  readonly hasObjects: boolean;
  readonly compound: CompoundFile;
  private readonly tableStream: Uint8Array;
  private readonly fib: DataView;
  private readonly pairs: number;
  private readonly pairCount: number;
  private readonly pieces: Piece[];
  private readonly characterPages: FormattingPages;
  private readonly paragraphPages: FormattingPages;
  private readonly characterCache = new Map<Uint8Array, Sprm[]>();
  private readonly paragraphCache = new Map<Uint8Array, { style: number; properties: Sprm[] }>();

  constructor(source: ArrayBuffer) {
    const compound = this.compound = new CompoundFile(source);
    if (compound.has("EncryptedPackage")) throw new Error("暂不支持打开加密的 Word 文件");
    const word = compound.read("WordDocument");
    if (!word) throw new Error("这个 OLE 文件不包含 Word 文档");
    this.word = word;
    this.fib = binaryView(word);
    if (this.fib.getUint16(0, true) !== 0xa5ec || !FILE_VERSIONS.has(this.fib.getUint16(2, true))) {
      throw new Error("仅支持 Word 97–2003 二进制格式的 .doc 文件");
    }
    const flags = this.fib.getUint16(10, true);
    if (flags & 0x0100) throw new Error("暂不支持打开加密的 .doc 文件");
    const table = compound.read(flags & 0x0200 ? "1Table" : "0Table");
    if (!table) throw new Error(".doc 文件缺少 Word 表流");
    this.tableStream = table;
    this.data = compound.read("Data") ?? EMPTY;
    this.hasObjects = compound.has("ObjectPool") || compound.has("\u0001Ole");

    const longCountOffset = 34 + this.fib.getUint16(32, true) * 2;
    const longCount = this.fib.getUint16(longCountOffset, true);
    const longs = longCountOffset + 2;
    this.pairs = longs + longCount * 4 + 2;
    this.pairCount = this.fib.getUint16(this.pairs - 2, true);
    if (longCount < 11 || this.pairCount <= DOC_TABLE.pieces || this.pairs + this.pairCount * 8 > word.length) {
      throw new Error(".doc 文件信息块不完整");
    }
    const count = (i: number): number => this.fib.getInt32(longs + i * 4, true);
    const lengths = [3, 4, 5, 7, 8, 9, 10].map(count);
    if (lengths.some((length) => length < 0)) throw new Error(".doc 文本长度无效");
    [this.bodyLength, this.footnoteLength, this.headerLength, this.commentLength, this.endnoteLength] = lengths;
    this.hasTextBoxes = lengths.slice(5).some(Boolean);
    const total = lengths.reduce((sum, length) => sum + length, 0);
    const result = this.readPieces(total + (total !== this.bodyLength ? 1 : 0));
    this.pieces = result.pieces;
    this.text = result.text;
    this.characterPages = new FormattingPages(word, this.table(DOC_TABLE.characterPages), false);
    this.paragraphPages = new FormattingPages(word, this.table(DOC_TABLE.paragraphPages), true);
  }

  listLevels(): Uint8Array {
    const at = this.pairs + DOC_TABLE.listDefinitions * 8;
    const offset = this.fib.getUint32(at, true) + this.fib.getUint32(at + 4, true);
    const end = this.fib.getUint32(this.pairs + DOC_TABLE.listOverrides * 8, true);
    return sliceBytes(this.tableStream, offset, (end >= offset ? end : this.tableStream.length) - offset);
  }

  table(index: number): Uint8Array {
    if (index >= this.pairCount) return EMPTY;
    const at = this.pairs + index * 8;
    const size = this.fib.getUint32(at + 4, true);
    return size === 0 ? EMPTY : sliceBytes(this.tableStream, this.fib.getUint32(at, true), size);
  }

  characterAt(cp: number): { end: number; properties: Sprm[] } {
    const piece = this.pieceAt(cp);
    const fc = piece.offset + (cp - piece.start) * piece.width;
    const run = this.characterPages.at(fc);
    let properties = this.characterCache.get(run.bytes);
    if (!properties) {
      properties = readSprms(run.bytes);
      this.characterCache.set(run.bytes, properties);
    }
    const end = Math.min(piece.end, cp + Math.max(1, Math.ceil((run.end - fc) / piece.width)));
    return { end, properties: piece.properties.length ? [...properties, ...piece.properties] : properties };
  }

  paragraphAt(cp: number): { style: number; properties: Sprm[] } {
    const piece = this.pieceAt(cp);
    const run = this.paragraphPages.at(piece.offset + (cp - piece.start) * piece.width);
    let entry = this.paragraphCache.get(run.bytes);
    if (!entry) {
      let properties = readSprms(run.bytes.subarray(2));
      const extended = properties.find(({ code }) => code === 0x6646 || code === 0x646b);
      if (extended) {
        const start = extended.operand.getUint32(0, true);
        const size = binaryView(sliceBytes(this.data, start, 2)).getUint16(0, true);
        properties = [...readSprms(sliceBytes(this.data, start + 2, size)), ...properties];
      }
      entry = { style: run.bytes.length >= 2 ? binaryView(run.bytes).getUint16(0, true) : 0, properties };
      this.paragraphCache.set(run.bytes, entry);
    }
    return piece.properties.length ? { style: entry.style, properties: [...entry.properties, ...piece.properties] } : entry;
  }

  private pieceAt(cp: number): Piece {
    return this.pieces[rangeIndex(this.pieces.length, (i) => this.pieces[i].start, cp)];
  }

  private readPieces(expectedLength: number): { pieces: Piece[]; text: string } {
    const clx = this.table(DOC_TABLE.pieces);
    const view = binaryView(clx);
    const propertyGroups: Sprm[][] = [];
    let offset = 0;
    while (clx[offset] === 1) {
      const size = view.getUint16(offset + 1, true);
      propertyGroups.push(readSprms(sliceBytes(clx, offset + 3, size)));
      offset += 3 + size;
    }
    if (clx[offset] !== 2) throw new Error(".doc 文件缺少文本片段表");
    const plc = new Plc(sliceBytes(clx, offset + 5, view.getUint32(offset + 1, true)), 8);
    if (plc.position(0) !== 0 || plc.position(plc.count) !== expectedLength) {
      throw new Error(".doc 文本片段表与文档长度不一致");
    }
    const pieces: Piece[] = [];
    const chunks: string[] = [];
    for (let i = 0; i < plc.count; i++) {
      const start = plc.position(i);
      const end = plc.position(i + 1);
      const record = plc.record(i);
      const fc = record.getUint32(2, true);
      const compressed = (fc & 0x40000000) !== 0;
      const width = compressed ? 1 : 2;
      const offset = (fc & 0x3fffffff) / (compressed ? 2 : 1);
      if (!Number.isInteger(offset) || end <= start || end > expectedLength) throw new Error(".doc 文本片段无效");
      const bytes = sliceBytes(this.word, offset, (end - start) * width);
      const prm = record.getUint16(6, true);
      const properties = prm & 1 ? propertyGroups[prm >>> 1] ?? [] : [];
      pieces.push({ start, end, offset, width, properties });
      chunks.push(decodeText(bytes, width));
    }
    return { pieces, text: chunks.join("") };
  }
}

// Keep UTF-16 code units intact across piece boundaries. Word positions count code units.
export function decodeText(bytes: Uint8Array, width: number): string {
  const view = binaryView(bytes);
  const chunks: string[] = [];
  const units: number[] = [];
  for (let at = 0; at < bytes.length; at += width) {
    const unit = width === 2 ? view.getUint16(at, true) : COMPRESSED_MAP[bytes[at]]?.charCodeAt(0) ?? bytes[at];
    units.push(unit);
    if (units.length === 4096) {
      chunks.push(String.fromCharCode(...units));
      units.length = 0;
    }
  }
  chunks.push(String.fromCharCode(...units));
  return chunks.join("");
}
