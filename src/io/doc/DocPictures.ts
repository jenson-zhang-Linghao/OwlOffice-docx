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
    let blip: OfficeArtRecord | undefined = record;
    if (record.type === 0xf007) {
      if (record.data.length < 36) continue;
      const fbse = binaryView(record.data);
      blip = readRecord(record.data, 36 + fbse.getUint8(33));
      if (!blip) blip = readRecord(wordStream, fbse.getUint32(28, true));
    }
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
