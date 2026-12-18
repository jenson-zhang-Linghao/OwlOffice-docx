import { DOC_TABLE, Plc, type BinaryWord } from "./BinaryWord";
import { readShape } from "./DocShapes";
import { readAnchor } from "./DocAnchors";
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
    const x = view.getUint16(32, true) || 1000;
    const y = view.getUint16(34, true) || 1000;
    if (x !== 1000 || y !== 1000) drawing.docPictureScale = { x, y };
    drawing.width = Math.max(1, twipToPx(width * x / 1000));
    drawing.height = Math.max(1, twipToPx(height * y / 1000));
    const frame = pictureShape(shape, 0);
    if (frame) applyTransform(drawing, frame);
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

interface PictureShape {
  type: number;
  id: number;
  index: number;
  flags: number;
  properties: Map<number, number>;
  order: number;
}

// A picture frame references the picture store. Preset shapes have no pib.
function pictureShape(shape: OfficeArtRecord, order: number): PictureShape | undefined {
  let id: number | undefined;
  let flags = 0, type = 0;
  const properties = new Map<number, number>();
  for (const item of children(shape)) {
    const view = binaryView(item.data);
    if (item.type === 0xf00a && view.byteLength >= 8) {
      type = item.instance;
      id = view.getUint32(0, true);
      flags = view.getUint32(4, true);
    }
    if ((item.type !== 0xf00b && item.type !== 0xf122) || item.instance * 6 > view.byteLength) continue;
    for (let i = 0; i < item.instance * 6; i += 6) {
      const code = view.getUint16(i, true);
      if (!(code & 0x8000)) properties.set(code, view.getInt32(i + 2, true));
    }
  }
  const index = (properties.get(0x4104) ?? 0) - 1;
  if (id === undefined || !type || (flags & 1) || (type === 75 && index < 0)) return;
  return { id, type, index, flags, properties, order };
}

function pictureAnchor(spa: DataView, shape: PictureShape): Drawing | undefined {
  const left = spa.getInt32(4, true);
  const top = spa.getInt32(8, true);
  const width = spa.getInt32(12, true) - left;
  const height = spa.getInt32(16, true) - top;
  if (width < 0 || height < 0 || ((!width || !height) && shape.type !== 20)) return undefined;
  const drawing = new Drawing();
  drawing.width = twipToPx(width);
  drawing.height = twipToPx(height);
  drawing.position = "anchor";
  const anchor = readAnchor(spa.getUint16(20, true), shape.properties);
  if (!anchor.leftAlign) anchor.left = twipToPx(left);
  if (!anchor.topAlign) anchor.top = twipToPx(top);
  anchor.zIndex = shape.order;
  drawing.anchorSet = anchor;
  applyTransform(drawing, shape);
  return drawing;
}

function applyTransform(drawing: Drawing, shape: PictureShape) {
  if (shape.flags & 0x40) drawing.flipH = true;
  if (shape.flags & 0x80) drawing.flipV = true;
  const rotation = shape.properties.get(4);
  if (rotation) drawing.rotation = rotation / 65536;
}

type PictureSource = Pick<BinaryWord, "text" | "bodyLength" | "table" | "word"> &
  Partial<Pick<BinaryWord, "footnoteLength" | "headerLength">>;

/** Grouped drawings require a separate coordinate transform. */
export async function readFloatingPictures(binary: PictureSource): Promise<Map<number, Drawing>> {
  const result = new Map<number, Drawing>();
  const data = binary.table(DOC_TABLE.drawings);
  const group = readRecord(data, 0);
  if (group?.type !== 0xf000) return result;
  const store = Array.from(children(group)).find(item => item.type === 0xf001);
  const pictures = store ? Array.from(children(store)) : [];
  const cache = new Map<number, ReturnType<typeof resolveImage> | undefined>();
  for (let at = group.end; at < data.length;) {
    const label = data[at];
    const container = readRecord(data, at + 1);
    if (container?.type !== 0xf002) break;
    at = container.end;
    if (label !== 0 && label !== 1) continue;
    // Header/footer anchors are relative to the header story, after body and footnotes.
    const base = label ? binary.bodyLength + (binary.footnoteLength ?? 0) : 0;
    const length = label ? binary.headerLength ?? 0 : binary.bodyLength;
    if (!length) continue;
    const positions = binary.table(label ? DOC_TABLE.headerShapes : DOC_TABLE.bodyShapes);
    if (positions.length < 34 || (positions.length - 4) % 30) continue;
    const shapes = new Map<number, PictureShape>();
    for (const block of children(container)) {
      if (block.type !== 0xf003) continue;
      for (const shape of children(block)) {
        if (shape.type !== 0xf004) continue;
        const picture = pictureShape(shape, shapes.size);
        if (picture) shapes.set(picture.id, picture);
      }
    }
    const anchors = new Plc(positions, 26);
    for (let i = 0; i < anchors.count; i++) {
      const cp = base + anchors.position(i);
      if (cp >= base + length || binary.text.charCodeAt(cp) !== 8) continue;
      const spa = anchors.record(i);
      const shape = shapes.get(spa.getUint32(0, true));
      if (!shape) continue;
      const drawing = pictureAnchor(spa, shape);
      if (!drawing) continue;
      if (shape.type !== 75) {
        drawing.shape = readShape(shape.type, shape.properties);
        if (drawing.shape) result.set(cp, drawing);
        continue;
      }
      const index = shape.index;
      if (!pictures[index]) continue;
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
  }
  return result;
}
