import { DOC_TABLE, Plc, type BinaryWord } from "./BinaryWord";
import { Drawing } from "../../model/inline/Drawing";
import { twipToPx } from "../../shared/units";
import { bytesToBase64, resolveImage } from "../docx/reader/drawing/RasterImage";
import { binaryView } from "./CompoundFile";

interface OfficeArtRecord {
  type: number;
  instance: number;
  data: Uint8Array;
  end: number;
}

const BITMAPS: Record<number, { extension: string; twoIds: number[] }> = {
  0xf01d: { extension: "jpg", twoIds: [0x46b, 0x6e3] },
  0xf01e: { extension: "png", twoIds: [0x6e1] },
  0xf01f: { extension: "dib", twoIds: [0x7a9] },
  0xf029: { extension: "tif", twoIds: [0x6e5] },
  0xf02a: { extension: "jpg", twoIds: [0x46b, 0x6e3] },
};
const METAFILES: Record<number, { extension: string; twoIds: number }> = {
  0xf01a: { extension: "emf", twoIds: 0x3d5 },
  0xf01b: { extension: "wmf", twoIds: 0x217 },
};

function readRecord(bytes: Uint8Array, offset: number): OfficeArtRecord | undefined {
  if (offset < 0 || offset + 8 > bytes.length) return undefined;
  const view = binaryView(bytes);
  const start = offset + 8;
  const end = start + view.getUint32(offset + 4, true);
  if (end > bytes.length) return undefined;
  return { type: view.getUint16(offset + 2, true), instance: view.getUint16(offset, true) >>> 4,
    data: bytes.subarray(start, end), end };
}

async function inflateMetafile(data: Uint8Array, size: number): Promise<Uint8Array | undefined> {
  // Limit the memory used by a single compressed picture before allocating its image buffer.
  if (size === 0 || size > 64 * 1024 * 1024 || typeof DecompressionStream === "undefined") return undefined;
  const output = new Uint8Array(size);
  const stream = new Blob([Uint8Array.from(data)]).stream().pipeThrough(new DecompressionStream("deflate"));
  const reader = stream.getReader();
  let at = 0;
  try {
    for (;;) {
      const { value, done } = await reader.read();
      if (done) return at === size ? output : undefined;
      if (value.length > output.length - at) {
        await reader.cancel();
        return undefined;
      }
      output.set(value, at);
      at += value.length;
    }
  } catch {
    return undefined;
  } finally {
    reader.releaseLock();
  }
}

async function imageFromBlip(record: OfficeArtRecord): Promise<{ extension: string; bytes: Uint8Array } | undefined> {
  const bitmap = BITMAPS[record.type];
  if (bitmap) {
    const data = record.data.subarray(bitmap.twoIds.includes(record.instance) ? 33 : 17);
    return data.length ? { extension: bitmap.extension, bytes: data } : undefined;
  }
  const metafile = METAFILES[record.type];
  if (!metafile) return undefined;
  const offset = record.instance === metafile.twoIds ? 32 : 16;
  if (record.data.length < offset + 34) return undefined;
  const view = binaryView(record.data);
  const size = view.getUint32(offset, true);
  const stored = view.getUint32(offset + 28, true);
  const compression = view.getUint8(offset + 32);
  if (offset + 34 + stored > record.data.length) return undefined;
  const data = record.data.subarray(offset + 34, offset + 34 + stored);
  const bytes = compression === 0xfe && stored === size ? data : compression === 0 ? await inflateMetafile(data, size) : undefined;
  return bytes?.length ? { extension: metafile.extension, bytes } : undefined;
}

export async function readInlinePicture(dataStream: Uint8Array, wordStream: Uint8Array, offset: number): Promise<Drawing | undefined> {
  if (offset < 0 || offset + 68 > dataStream.length) return undefined;
  const view = binaryView(dataStream.subarray(offset));
  const length = view.getUint32(0, true);
  const mode = view.getUint16(6, true);
  if (view.getUint16(4, true) !== 68 || length < 68 || length > view.byteLength || (mode !== 0x64 && mode !== 0x66)) return undefined;
  const bytes = dataStream.subarray(offset, offset + length);
  const start = mode === 0x66 ? 69 + (bytes[68] ?? 0) : 68;
  const shape = readRecord(bytes, start);
  if (shape?.type !== 0xf004) return undefined;
  for (let at = shape.end; at < bytes.length;) {
    const record = readRecord(bytes, at);
    if (!record) return undefined;
    at = record.end;
    const blip = pictureRecord(record, wordStream);
    const image = blip && await imageFromBlip(blip);
    if (!image) continue;
    const resolved = resolveImage(image.extension, bytesToBase64(image.bytes));
    const width = view.getInt16(28, true);
    const height = view.getInt16(30, true);
    const drawing = new Drawing();
    drawing.width = Math.max(1, twipToPx(width * (view.getUint16(32, true) || 1000) / 1000));
    drawing.height = Math.max(1, twipToPx(height * (view.getUint16(34, true) || 1000) / 1000));
    drawing.url = resolved.display;
    drawing.sourceUrl = resolved.source;
    return drawing;
  }
  return undefined;
}

function pictureRecord(record: OfficeArtRecord, word: Uint8Array): OfficeArtRecord | undefined {
  if (record.type !== 0xf007) return record;
  if (record.data.length < 36) return undefined;
  const fbse = binaryView(record.data);
  return readRecord(record.data, 36 + fbse.getUint8(33)) ?? readRecord(word, fbse.getUint32(28, true));
}

function* children(container: OfficeArtRecord): Generator<OfficeArtRecord> {
  for (let at = 0; at < container.data.length;) {
    const child = readRecord(container.data, at);
    if (!child) break;
    yield child;
    at = child.end;
  }
}

// 正文形状的 FSP.spid 对应 Spa.lid。pib 是图片库中的一基索引。
function pictureIndex(shape: OfficeArtRecord): [number, number] | undefined {
  let id: number | undefined;
  let index = 0;
  for (const item of children(shape)) {
    const view = binaryView(item.data);
    if (item.type === 0xf00a && item.instance === 75 && view.byteLength >= 8) id = view.getUint32(0, true);
    if (item.type !== 0xf00b || item.instance * 6 > view.byteLength) continue;
    for (let i = 0; i < item.instance * 6; i += 6) {
      if (view.getUint16(i, true) === 0x4104) index = view.getUint32(i + 2, true);
    }
  }
  return id !== undefined && index > 0 ? [id, index - 1] : undefined;
}

function pictureAnchor(spa: DataView): Drawing | undefined {
  const left = spa.getInt32(4, true);
  const top = spa.getInt32(8, true);
  const width = spa.getInt32(12, true) - left;
  const height = spa.getInt32(16, true) - top;
  const flags = spa.getUint16(20, true);
  if (width <= 0 || height <= 0) return undefined;
  const drawing = new Drawing();
  drawing.width = twipToPx(width);
  drawing.height = twipToPx(height);
  drawing.position = "anchor";
  const wrapType = (["square", "nowrap", "square", "none", "tight", "through"] as const)[(flags >> 5) & 15];
  drawing.anchorSet = {
    leftFrom: ["margin", "page", "column"][(flags >> 1) & 3], left: twipToPx(left),
    topFrom: ["margin", "page", "paragraph"][(flags >> 3) & 3], top: twipToPx(top),
    wrapType, wrapSide: (["both", "left", "right", "largest"] as const)[(flags >> 9) & 15],
    behind: wrapType === "none" && !!(flags & 0x4000),
  };
  return drawing;
}

/** 只处理正文的独立图片框。组内图形需要另做坐标变换。 */
export async function readFloatingPictures(binary: Pick<BinaryWord, "text" | "bodyLength" | "table" | "word">): Promise<Map<number, Drawing>> {
  const result = new Map<number, Drawing>();
  const positions = binary.table(DOC_TABLE.bodyShapes);
  if (positions.length < 34 || (positions.length - 4) % 30) return result;
  const data = binary.table(DOC_TABLE.drawings);
  const group = readRecord(data, 0);
  if (group?.type !== 0xf000) return result;
  const store = Array.from(children(group)).find(item => item.type === 0xf001);
  if (!store) return result;
  const pictures = Array.from(children(store));
  const indices = new Map<number, number>();
  // OfficeArtContent 中的每个绘图容器前有一个正文或页眉标记。
  for (let at = group.end; at < data.length;) {
    const label = data[at];
    const container = readRecord(data, at + 1);
    if (container?.type !== 0xf002) break;
    at = container.end;
    if (label !== 0) continue;
    for (const block of children(container)) {
      if (block.type !== 0xf003) continue;
      for (const shape of children(block)) {
        if (shape.type !== 0xf004) continue;
        const pair = pictureIndex(shape);
        if (pair) indices.set(...pair);
      }
    }
  }
  const anchors = new Plc(positions, 26);
  const cache = new Map<number, ReturnType<typeof resolveImage> | undefined>();
  for (let i = 0; i < anchors.count; i++) {
    const cp = anchors.position(i);
    if (cp >= binary.bodyLength || binary.text.charCodeAt(cp) !== 8) continue;
    const spa = anchors.record(i);
    const index = indices.get(spa.getUint32(0, true));
    if (index === undefined || !pictures[index]) continue;
    const drawing = pictureAnchor(spa);
    if (!drawing) continue;
    if (!cache.has(index)) {
      const blip = pictureRecord(pictures[index], binary.word);
      const image = blip && await imageFromBlip(blip);
      cache.set(index, image ? resolveImage(image.extension, bytesToBase64(image.bytes)) : undefined);
    }
    const resolved = cache.get(index);
    if (!resolved) continue;
    drawing.url = resolved.display;
    drawing.sourceUrl = resolved.source;
    result.set(cp, drawing);
  }
  return result;
}
