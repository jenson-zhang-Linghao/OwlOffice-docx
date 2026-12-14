import { JpxImage } from "jpeg2000";
import { checkSize, type DecodedImage } from "./DecodedImage";

// Accept a raw J2K codestream or the contiguous codestream box in a JP2 container.
function codestream(bytes: Uint8Array): Uint8Array {
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  if (v.getUint16(0) === 0xff4f) return bytes;
  if (v.getUint32(4) !== 0x6a502020 || v.getUint32(8) !== 0x0d0a870a) throw new Error("Invalid JP2 signature");
  for (let at = 0; at + 8 <= v.byteLength;) {
    let size = v.getUint32(at) || v.byteLength - at;
    const header = size === 1 ? 16 : 8;
    if (size === 1) size = Number(v.getBigUint64(at + 8));
    if (size < header || at + size > v.byteLength) break;
    if (v.getUint32(at + 4) === 0x6a703263) return bytes.subarray(at + header, at + size);
    at += size;
  }
  throw new Error("Missing JP2 codestream");
}

export function decodeJpeg2000(bytes: Uint8Array): DecodedImage {
  const stream = codestream(bytes);
  const view = new DataView(stream.buffer, stream.byteOffset, stream.length);
  const u32 = (at: number) => view.getUint32(at);
  // Validate the SIZ record before the decoder allocates its tile grid.
  const x = u32(16), y = u32(20);
  const width = u32(8) - x, height = u32(12) - y;
  checkSize(width, height);
  const tw = u32(24), th = u32(28), tx = u32(32), ty = u32(36);
  const channels = view.getUint16(40);
  if (u32(0) !== 0xff4fff51 || view.getUint16(4) !== 38 + 3 * channels ||
      channels < 1 || channels > 4 || !tw || !th || x < tx || y < ty || x >= tx + tw || y >= ty + th ||
      Math.ceil((u32(8) - tx) / tw) * Math.ceil((u32(12) - ty) / th) > 16384) {
    throw new Error("Invalid JPEG 2000 layout");
  }
  for (let c = 0; c < channels; c++) {
    if (stream[43 + 3 * c] !== 1 || stream[44 + 3 * c] !== 1) throw new Error("Subsampled JPEG 2000");
  }

  // jpeg2000 uses three Buffer accessors. Supply them on this view only.
  const input = Object.assign(stream, {
    readInt8: (at: number) => view.getInt8(at),
    readUInt16BE: (at: number) => view.getUint16(at),
    readUInt32BE: u32,
  });
  const image = Object.assign(new JpxImage(), { failOnCorruptedImage: true });
  image.parse(input);
  if (image.width !== width || image.height !== height || image.componentsCount !== channels) {
    throw new Error("Inconsistent JPEG 2000 dimensions");
  }
  const data = new Uint8ClampedArray(width * height * 4);
  let pixels = 0;
  for (const tile of image.tiles) {
    const left = tile.left - x, top = tile.top - y;
    if (left < 0 || top < 0 || left + tile.width > width || top + tile.height > height ||
        tile.items.length !== tile.width * tile.height * channels) throw new Error("Invalid JPEG 2000 tile");
    let src = 0;
    for (let row = 0; row < tile.height; row++) {
      let dest = 4 * ((top + row) * width + left);
      for (let col = 0; col < tile.width; col++) {
        data[dest++] = tile.items[src];
        data[dest++] = tile.items[src + (channels >= 3 ? 1 : 0)];
        data[dest++] = tile.items[src + (channels >= 3 ? 2 : 0)];
        data[dest++] = channels % 2 === 0 ? tile.items[src + channels - 1] : 255;
        src += channels;
      }
    }
    pixels += tile.width * tile.height;
  }
  if (pixels !== width * height) throw new Error("Incomplete JPEG 2000 image");
  return { width, height, data };
}
