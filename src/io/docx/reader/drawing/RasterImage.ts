/** 把 Word 媒体转成浏览器能画的 data URL，并保留原始字节供写回。 */
import { browserImageMime, imageExtension, needsPicturePreview, pictureKind } from "../../../ImageFormat";
import { readEmfPlusPreview } from "./EmfPlusPreview";
import { metafilePreview } from "./MetafilePreview";
import { tiffPreview } from "./TiffPreview";

export interface ResolvedImage {
  size?: { width: number; height: number };
  /** 画布使用。可包含从 EMF+ 绘图指令生成的 SVG。 */
  display?: string;
  /** 写回使用，保持 docx 里的原始格式。 */
  source: string;
}

// Base64 prefixes of the little- and big-endian TIFF signatures.
export function hasTiffHeader(base64: string): boolean {
  return base64.startsWith("SUkqA") || base64.startsWith("TU0AK");
}

export function resolveImage(ext: string, base64: string): ResolvedImage {
  const kind = hasTiffHeader(base64) ? "tiff" : pictureKind(ext, base64);
  const source = imageSourceUrl(kind, base64);
  const native = browserImageMime(kind);
  if (native) {
    return { display: source, source };
  }
  if (needsPicturePreview(kind)) return { source };
  const bytes = base64ToBytes(base64);
  const sniffed = sniffImage(bytes);
  if (sniffed) {
    return { display: sniffed, source };
  }
  if (kind === "dib") {
    // A DOC stores a packed DIB without the 14-byte BMP file header.
    if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
      const bmp = dataUrl("image/bmp", base64);
      return { display: bmp, source: bmp };
    }
    const info = dibInfo(bytes, 0);
    if (!info) return { source };
    const bmp = bmpDataUrl(bytes);
    return { display: bmp, source: bmp, size: { width: info.width, height: info.height } };
  }
  if (kind === "emf") {
    const preview = readEmfPlusPreview(bytes);
    if (preview.recognized) {
      // EMF+ Dual 另有完整的 GDI 记录，不能用其中单独一张纹理代替整幅图。
      const svg = preview.svg ?? (preview.dual ? metafilePreview("emf", bytes, stretchPreview) : undefined);
      const display = svg ? dataUrl("image/svg+xml", bytesToBase64(new TextEncoder().encode(svg))) : undefined;
      return { display, source };
    }
  }
  if (kind === "emf" || kind === "wmf") {
    const svg = metafilePreview(kind, bytes, stretchPreview);
    if (svg) return { display: dataUrl("image/svg+xml", bytesToBase64(new TextEncoder().encode(svg))), source };
  }
  if (kind === "tiff") {
    const preview = tiffPreview(bytes);
    if (!preview) return { source };
    const { bmp, width, height } = preview;
    return { display: dataUrl("image/bmp", bytesToBase64(bmp)), size: { width, height }, source };
  }
  const embedded = embeddedBitmap(bytes);
  if (embedded.display) {
    return { display: embedded.display, source };
  }
  return embedded.dib ? { display: bmpDataUrl(embedded.dib), source } : { source };
}

export function imageSourceUrl(ext: string, base64: string): string {
  const kind = imageExtension(ext);
  return dataUrl(browserImageMime(kind) ?? `image/${kind || "png"}`, base64);
}

export function base64ToBytes(data: string): Uint8Array<ArrayBuffer> {
  const binary = atob(data);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    binary += String.fromCharCode(...bytes.subarray(i, i + step));
  }
  return btoa(binary);
}

function dataUrl(mime: string, base64: string): string {
  return `data:${mime};base64,${base64}`;
}

function bmpDataUrl(dib: Uint8Array): string {
  return dataUrl("image/bmp", bytesToBase64(bmpFile(dib)));
}

function sniffImage(bytes: Uint8Array): string | undefined {
  if (bytes.length >= 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    return dataUrl("image/png", bytesToBase64(bytes));
  }
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    return dataUrl("image/jpeg", bytesToBase64(bytes));
  }
  return undefined;
}

/** EMF 的 STRETCHDIBITS，以及文件里直接嵌着的 DIB。 */
function embeddedBitmap(bytes: Uint8Array): { dib?: Uint8Array; display?: string } {
  let best: Uint8Array | undefined;
  let bestPixels = 0;
  let display: string | undefined;
  const consider = (dib: Uint8Array | undefined) => {
    if (!dib || !dibInfo(dib, 0)) {
      return;
    }
    const pixels = Math.abs(readI32(dib, 4)) * Math.abs(readI32(dib, 8));
    if (pixels > bestPixels) {
      best = dib;
      bestPixels = pixels;
    }
  };
  let offset = 0;
  while (offset + 8 <= bytes.length) {
    const type = readU32(bytes, offset);
    const size = readU32(bytes, offset + 4);
    if (size < 8 || offset + size > bytes.length) {
      break;
    }
    if (type === 81) {
      const found = stretchBitmap(bytes, offset);
      display = found.display ?? display;
      consider(found.dib);
    }
    if (type === 14) {
      break;
    }
    offset += size;
  }
  consider(scanDib(bytes));
  return { dib: best, display };
}

function stretchPreview(record: Uint8Array, width: number, height: number): string | undefined {
  const { dib } = stretchBitmap(record, 0);
  if (!dib) return;
  const info = dibInfo(dib, 0);
  if (info && info.width === width && info.height === height) return bmpDataUrl(dib);
}

function stretchBitmap(bytes: Uint8Array, record: number): { dib?: Uint8Array; display?: string } {
  if (record + 64 > bytes.length) {
    return {};
  }
  const offBmi = readU32(bytes, record + 48);
  const cbBmi = readU32(bytes, record + 52);
  const offBits = readU32(bytes, record + 56);
  const cbBits = readU32(bytes, record + 60);
  if (cbBits > 0 && record + offBits + cbBits <= bytes.length) {
    const bits = bytes.subarray(record + offBits, record + offBits + cbBits);
    const sniffed = sniffImage(bits);
    if (sniffed) {
      return { display: sniffed };
    }
  }
  if (cbBmi < 40 || record + offBmi + cbBmi > bytes.length || record + offBits + cbBits > bytes.length) {
    return {};
  }
  const bmi = bytes.subarray(record + offBmi, record + offBmi + cbBmi);
  const bits = bytes.subarray(record + offBits, record + offBits + cbBits);
  const compression = readU32(bmi, 16);
  if (compression === 4 || compression === 5) {
    return {};
  }
  const dib = new Uint8Array(bmi.length + bits.length);
  dib.set(bmi, 0);
  dib.set(bits, bmi.length);
  return { dib };
}

/** Support packed BMP core, info, V4 and V5 headers. Inline V4/V5 masks are already part of the header. */
function dibInfo(bytes: Uint8Array, at: number) {
  const header = readU32(bytes, at);
  if (![12, 40, 52, 56, 108, 124].includes(header) || at + header > bytes.length) return;
  const core = header === 12;
  const width = core ? readU16(bytes, at + 4) : readI32(bytes, at + 4);
  const height = core ? readU16(bytes, at + 6) : Math.abs(readI32(bytes, at + 8));
  const planes = readU16(bytes, at + (core ? 8 : 12));
  const bits = readU16(bytes, at + (core ? 10 : 14));
  const compression = core ? 0 : readU32(bytes, at + 16);
  const colors = core ? 0 : readU32(bytes, at + 32);
  if (planes !== 1 || width < 1 || height < 1 || width > 32767 || height > 32767 || width * height > 25_000_000) return;
  if (![1, 4, 8, 16, 24, 32].includes(bits) || (compression !== 0 && !(compression === 3 && (bits === 16 || bits === 32)))) return;
  if (bits <= 8 && colors > (1 << bits)) return;
  const entries = colors || (bits <= 8 ? 1 << bits : 0);
  const masks = compression === 3 && header === 40 ? 12 : 0;
  const offset = header + masks + entries * (core ? 3 : 4);
  const length = offset + Math.ceil(width * bits / 32) * 4 * height;
  if (at + length > bytes.length) return;
  return { width, height, offset, length };
}

function scanDib(bytes: Uint8Array): Uint8Array | undefined {
  let best: Uint8Array | undefined;
  let bestPixels = 0;
  for (let i = 0; i + 40 < bytes.length; i += 1) {
    if (bytes[i] !== 40 && bytes[i] !== 108 && bytes[i] !== 124) continue;
    const info = dibInfo(bytes, i);
    if (info && info.width * info.height > bestPixels) {
      bestPixels = info.width * info.height;
      best = bytes.subarray(i, i + info.length);
    }
  }
  return best;
}

function bmpFile(dib: Uint8Array): Uint8Array {
  const info = dibInfo(dib, 0);
  if (!info) throw new Error("Invalid packed bitmap");
  const pixelOffset = 14 + info.offset;
  const file = new Uint8Array(14 + dib.length);
  file[0] = 0x42;
  file[1] = 0x4d;
  writeU32(file, 2, file.length);
  writeU32(file, 10, pixelOffset);
  file.set(dib, 14);
  return file;
}

function readU16(bytes: Uint8Array, offset: number): number {
  return bytes[offset] | (bytes[offset + 1] << 8);
}

function readU32(bytes: Uint8Array, offset: number): number {
  return (bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24)) >>> 0;
}

function readI32(bytes: Uint8Array, offset: number): number {
  return readU32(bytes, offset) | 0;
}

function writeU32(bytes: Uint8Array, offset: number, value: number): void {
  bytes[offset] = value & 0xff;
  bytes[offset + 1] = (value >> 8) & 0xff;
  bytes[offset + 2] = (value >> 16) & 0xff;
  bytes[offset + 3] = (value >> 24) & 0xff;
}
