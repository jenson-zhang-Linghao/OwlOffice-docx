import { decodeImage, toRGBA8, type IFD } from "utif2";

const MAX_PIXELS = 25_000_000;
const MAX_DIMENSION = 32_767;
const IMAGE_TAGS = new Set([
  256, 257, 258, 259, 262, 266, 273, 274, 277, 278, 279, 284, 292, 317, 320,
  322, 323, 324, 325, 338, 339, 347,
]);

// Only read the first page's numeric image fields. Never follow the linked list
// of pages, nested EXIF directories or arbitrary private metadata.
function firstPage(bytes: Uint8Array): Record<string, number[]> | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  const le = view.getUint16(0) === 0x4949;
  if (!le && view.getUint16(0) !== 0x4d4d) return;
  const short = (at: number) => view.getUint16(at, le);
  const long = (at: number) => view.getUint32(at, le);
  if (short(2) !== 42) return;
  const offset = long(4);
  const count = short(offset);
  if (offset < 8 || offset + 2 + count * 12 > bytes.length) return;
  const tags: Record<string, number[]> = {};
  for (let i = 0; i < count; i++) {
    const at = offset + 2 + i * 12;
    const id = short(at);
    if (!IMAGE_TAGS.has(id)) continue;
    const type = short(at + 2);
    const size = type === 3 ? 2 : type === 4 ? 4 : type === 1 || type === 7 ? 1 : 0;
    const n = long(at + 4);
    const key = "t" + id;
    if (!size || !n || n > 65536 || tags[key]) return;
    const start = n * size <= 4 ? at + 8 : long(at + 8);
    if (start + n * size > bytes.length) return;
    tags[key] = Array.from({ length: n }, (_, j) => {
      const pos = start + j * size;
      return size === 2 ? short(pos) : size === 4 ? long(pos) : bytes[pos];
    });
  }
  // Some legacy RGB pictures omit tags supplied implicitly by their writer.
  if (tags.t262?.[0] === 2) {
    tags.t258 ??= [8];
    tags.t277 ??= [3];
  }
  return tags;
}

function validLayout(tags: Record<string, number[]>, length: number): boolean {
  const width = tags.t256?.[0], height = tags.t257?.[0];
  if (!width || !height || width > MAX_DIMENSION || height > MAX_DIMENSION || width * height > MAX_PIXELS) return false;
  const compression = tags.t259?.[0] ?? 1;
  const photo = tags.t262?.[0];
  const bits = tags.t258?.[0] ?? 1;
  const samples = tags.t277?.[0] ?? 1;
  if (tags.t317 && ![1, 2].includes(tags.t317[0])) return false;
  if (compression === 7 && (bits !== 8 || samples !== 3)) return false;
  if (![1, 2, 3, 4, 5, 7, 8, 32946, 32773].includes(compression) ||
      (tags.t284?.[0] ?? 1) !== 1 || tags.t258?.some(b => b !== bits) ||
      tags.t339?.some(format => format !== 1)) return false;
  if (compression >= 2 && compression <= 4 && (bits !== 1 || samples !== 1)) return false;
  switch (photo) {
    case 0: case 1:
      if (samples !== 1 || ![1, 8, 16].includes(bits)) return false;
      break;
    case 2:
      if (![3, 4].includes(samples) || ![8, 16].includes(bits)) return false;
      break;
    case 3:
      if (samples !== 1 || ![1, 2, 4, 8].includes(bits) || tags.t320?.length !== 3 * (1 << bits)) return false;
      break;
    case 5:
      if (samples !== 4 || bits !== 8) return false;
      break;
    case 6:
      if (compression !== 7 || samples !== 3 || bits !== 8) return false;
      break;
    default: return false;
  }
  const tiled = !!tags.t322;
  const w = tiled ? tags.t322[0] : width;
  const h = tiled ? tags.t323?.[0] : Math.min(height, tags.t278?.[0] ?? height);
  const offsets = tiled ? tags.t324 : tags.t273;
  const sizes = tiled ? tags.t325 : tags.t279;
  if (!w || !h || w > MAX_DIMENSION || h > MAX_DIMENSION || w * h > MAX_PIXELS ||
      offsets?.length !== Math.ceil(width / w) * Math.ceil(height / h) || sizes?.length !== offsets.length) return false;
  const stride = Math.ceil(w * bits * samples / 8);
  let total = 0;
  return offsets.every((offset, i) => {
    const size = sizes[i];
    total += size;
    const rows = tiled ? h : Math.min(h, height - i * h);
    return size > 0 && offset + size <= length && total <= length && (compression !== 1 || size >= rows * stride);
  });
}

/** Produce a bottom-up BMP preview. The original TIFF stays intact for DOCX export. */
export function tiffPreview(bytes: Uint8Array<ArrayBuffer>) {
  try {
    const tags = firstPage(bytes);
    if (!tags || !validLayout(tags, bytes.length)) return;
    const orientation = tags.t274?.[0] ?? 1;
    // decodeImage populates the dimensions and pixels on the supplied directory.
    const page = tags as IFD & typeof tags;
    const buffer = bytes.byteOffset || bytes.length !== bytes.buffer.byteLength ? bytes.slice().buffer : bytes.buffer;
    decodeImage(buffer, page);
    if (!page.data?.length) return;
    const rotated = orientation >= 5 && orientation <= 8;
    const width = rotated ? page.height : page.width;
    const height = rotated ? page.width : page.height;
    const flipX = [2, 3, 6, 7].includes(orientation);
    const flipY = [3, 4, 7, 8].includes(orientation);
    // Avoid expanding a one-bit fax scan to both RGBA and a full-color bitmap.
    const mono = (tags.t258?.[0] ?? 1) === 1 && tags.t262[0] <= 1;
    const depth = mono ? 1 : 24;
    const start = mono ? 62 : 54;
    const stride = Math.ceil(width * depth / 32) * 4;
    const bmp = new Uint8Array(start + stride * height);
    const header = new DataView(bmp.buffer);
    header.setUint16(0, 0x4d42, true);
    header.setUint32(2, bmp.length, true);
    header.setUint32(10, start, true);
    header.setUint32(14, 40, true);
    header.setUint32(18, width, true);
    header.setUint32(22, height, true);
    header.setUint16(26, 1, true);
    header.setUint16(28, depth, true);
    if (mono) {
      // PhotometricInterpretation determines which palette entry is white.
      header.setUint32(54 + tags.t262[0] * 4, 0xffffff, true);
      const pitch = Math.ceil(page.width / 8);
      for (let y = 0; y < height; y++) {
        const v = flipY ? height - 1 - y : y;
        const dest = start + (height - 1 - y) * stride;
        if (!rotated && !flipX) {
          bmp.set(page.data.subarray(v * pitch, (v + 1) * pitch), dest);
          continue;
        }
        for (let x = 0; x < width; x++) {
          const u = flipX ? width - 1 - x : x;
          const sx = rotated ? v : u, sy = rotated ? u : v;
          if (page.data[sy * pitch + (sx >> 3)] & (128 >> (sx & 7))) bmp[dest + (x >> 3)] |= 128 >> (x & 7);
        }
      }
      return { bmp, width, height };
    }
    const rgba = toRGBA8(page);
    for (let y = 0; y < height; y++) {
      const v = flipY ? height - 1 - y : y;
      let dest = start + (height - 1 - y) * stride;
      for (let x = 0; x < width; x++) {
        const u = flipX ? width - 1 - x : x;
        const src = 4 * (rotated ? u * page.width + v : v * page.width + u);
        bmp[dest++] = rgba[src + 2];
        bmp[dest++] = rgba[src + 1];
        bmp[dest++] = rgba[src];
      }
    }
    return { bmp, width, height };
  } catch {
    // An unreadable picture must not prevent opening the rest of the document.
    return;
  }
}
