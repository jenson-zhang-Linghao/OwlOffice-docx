import type { Drawing } from "../../../model/inline/Drawing";
import { base64ToBytes } from "../../../shared/base64";
import { pxToEmu, pxToTwip, twipToPx } from "../../../shared/units";
import { drawingFlags } from "../DocShapes";
import { Bytes } from "./Bytes";

// OfficeArtBlip type, record type, instance.
const formats: Record<string, [number, number, number]> = {
  emf: [2, 0xf01a, 0x3d4], wmf: [3, 0xf01b, 0x216], jpeg: [5, 0xf01d, 0x46a],
  png: [6, 0xf01e, 0x6e0], dib: [7, 0xf01f, 0x7a8], bmp: [7, 0xf01f, 0x7a8], tiff: [17, 0xf029, 0x6e4],
};

function dimension(px: number, scale = 1000): [number, number] {
  const goal = Math.round(px / twipToPx(scale / 1000));
  // Reuse the original factor only if it still represents the displayed size exactly.
  if (goal > 0 && goal <= 32767 && twipToPx(goal * scale / 1000) === px) return [goal, scale];
  return [Math.min(32767, Math.max(1, pxToTwip(px))), 1000];
}

export function inlinePicture(data: Bytes, drawing: Drawing, id: number): number {
  const start = data.align(4).length;
  const [width, x] = dimension(drawing.width, drawing.docPictureScale?.x);
  const [height, y] = dimension(drawing.height, drawing.docPictureScale?.y);
  const props = new Bytes();
  if (drawing.rotation) props.u16(4).u32(Math.round(drawing.rotation * 65536));
  props.u16(0x4104).u32(1);
  // PICF (MM_SHAPE), OfficeArtSpContainer with FSP, pib and ClientAnchor.
  data.u32(0).u16(68).u16(100).zeros(20).u16(width).u16(height).u16(x).u16(y).zeros(32)
    .u16(15).u16(0xf004).u32(36 + props.length)
    .u16(0x4b2).u16(0xf00a).u32(8).u32(1024 + id).u32(drawingFlags(drawing))
    .u16((props.length / 6 << 4) | 3).u16(0xf00b).u32(props.length).add(props.bytes())
    .u16(0).u16(0xf010).u32(4).u32(0x80000000);
  writePictureEntry(data, drawing, id);
  data.set32(start, data.length - start);
  return start;
}

/** An inline FBSE embeds the BLIP. A picture store may reference the WordDocument stream. */
export function writePictureEntry(data: Bytes, drawing: Drawing, id: number, delayed?: Bytes, references = 1): void {
  for (const url of [drawing.sourceUrl, drawing.url]) {
    const match = /^data:image\/(?:x-)?(\w+);base64,/i.exec(url ?? "");
    if (!url || !match || !Object.hasOwn(formats, match[1])) continue;
    const [kind, type, instance] = formats[match[1]];
    let bytes: Uint8Array = base64ToBytes(url.slice(match[0].length));
    if (kind === 7 && bytes[0] === 66 && bytes[1] === 77) bytes = bytes.subarray(14);
    const width = pxToTwip(drawing.width);
    const height = pxToTwip(drawing.height);
    const blipLength = bytes.length + (kind < 4 ? 50 : 17);
    const uid = new Bytes().u32(id).zeros(12).bytes();
    data.u16((kind << 4) | 2).u16(0xf007).u32(delayed ? 36 : 44 + blipLength).u8(kind).u8(kind).add(uid)
      .u16(0xff).u32(8 + blipLength).u32(references).u32(delayed?.length ?? 0xffffffff).zeros(4);
    const blip = delayed ?? data;
    blip.u16(instance << 4).u16(type).u32(blipLength).add(uid);
    if (kind < 4) {
      blip.u32(bytes.length).zeros(8).u32(width).u32(height).u32(pxToEmu(drawing.width)).u32(pxToEmu(drawing.height))
        .u32(bytes.length).u8(0xfe).u8(0xfe);
    } else blip.u8(0xff);
    blip.add(bytes);
    return;
  }
  throw new Error("DOC 无法保留此图片或绘图对象，请另存为 DOCX。");
}
