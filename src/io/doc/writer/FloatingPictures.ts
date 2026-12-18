import type { Drawing } from "../../../model/inline/Drawing";
import { pxToTwip } from "../../../shared/units";
import { anchorFlags, anchorProperties } from "../DocAnchors";
import { Bytes } from "./Bytes";
import { drawingFlags, shapeProperties, shapeType } from "../DocShapes";
import { writePictureEntry } from "./InlinePicture";

interface Picture {
  cp: number;
  drawing: Drawing;
  index: number;
}

function container(type: number, payload: Bytes, instance = 0): Bytes {
  return new Bytes().u16((instance << 4) | 15).u16(type).u32(payload.length).add(payload.bytes());
}

function shapeRecord(pic: Picture, spid: number, anchorIndex: number): Bytes {
  const { drawing, index } = pic;
  const type = drawing.shape ? shapeType(drawing.shape) : 75;
  const shape = new Bytes().u16((type << 4) | 2).u16(0xf00a).u32(8).u32(spid).u32(drawingFlags(drawing));
  const properties = new Bytes();
  if (drawing.rotation) properties.u16(4).u32(Math.round(drawing.rotation * 65536));
  if (drawing.shape) {
    for (const [code, value] of shapeProperties(drawing.shape)) properties.u16(code).u32(value);
  } else properties.u16(0x4104).u32(index); // pib is one-based
  for (const [code, value] of anchorProperties(drawing.anchorSet ?? {})) properties.u16(code).u32(value);
  shape.u16((properties.length / 6 << 4) | 3).u16(0xf00b).u32(properties.length).add(properties.bytes())
    .u16(0).u16(0xf010).u32(4).u32(anchorIndex);
  return container(0xf004, shape);
}

// PlcfSpa records stay in character order. OfficeArt shapes are in stacking order.
function drawingGroup(pictures: Picture[], header: boolean, first: number, end: number, reserved: number) {
  const positions = new Bytes();
  const rectangles = new Bytes();
  const root = new Bytes().u16(1).u16(0xf009).u32(16).zeros(16)
    .u16(2).u16(0xf00a).u32(8).u32(first).u32(5);
  const group = new Bytes().add(container(0xf004, root).bytes());
  const shapes = pictures.map((pic, i) => {
    const { drawing, cp } = pic;
    const anchor = drawing.anchorSet ?? {};
    const left = pxToTwip(anchor.left ?? 0);
    const top = pxToTwip(anchor.top ?? 0);
    const minimum = drawing.shape?.preset === "line" ? 0 : 1;
    const width = Math.max(minimum, pxToTwip(drawing.width));
    const height = Math.max(minimum, pxToTwip(drawing.height));
    const spid = first + reserved + i + 1;
    positions.u32(cp);
    rectangles.u32(spid).u32(left).u32(top).u32(left + width).u32(top + height)
      .u16(anchorFlags(anchor) | Number(header)).u32(0);
    return { order: anchor.zIndex ?? i, shape: shapeRecord(pic, spid, i) };
  });
  for (const { shape } of shapes.sort((a, b) => a.order - b.order)) group.add(shape.bytes());
  const dg = new Bytes().u16(header ? 0x20 : 0x10).u16(0xf008).u32(8)
    .u32(pictures.length + 1).u32(first + reserved + pictures.length).add(container(0xf003, group).bytes());
  return {
    positions: positions.u32(end).add(rectangles.bytes()).bytes(),
    drawing: new Bytes().u8(Number(header)).add(container(0xf002, dg).bytes()).bytes(),
  };
}

export class FloatingPictures {
  private body: Picture[] = [];
  private headers: Picture[] = [];
  private images = new Map<string, { index: number; drawing: Drawing; references: number }>();

  get size() { return this.body.length + this.headers.length; }

  add(cp: number, drawing: Drawing, header: boolean) {
    if (drawing.shape) {
      (header ? this.headers : this.body).push({ cp, drawing, index: 0 });
      return;
    }
    const key = drawing.sourceUrl ?? drawing.url ?? "";
    let entry = this.images.get(key);
    if (!entry) {
      if (this.images.size === 4095) throw new Error("浮动图片数量超出 DOC 限制，请另存为 DOCX。");
      entry = { index: this.images.size + 1, drawing, references: 0 };
      this.images.set(key, entry);
    }
    entry.references++;
    (header ? this.headers : this.body).push({ cp, drawing, index: entry.index });
  }

  write(word: Bytes, total: number, headerLength: number, inlineCount: number) {
    if (!this.size) return;
    const store = new Bytes();
    for (const { index, drawing, references } of this.images.values()) {
      writePictureEntry(store, drawing, inlineCount + index, word, references);
    }
    // FDGG allocates clusters of 1024 shape IDs, separately for each drawing.
    const clusters = new Bytes();
    let maxId = 0, shapeCount = 0;
    function build(pictures: Picture[], header: boolean) {
      const first = (clusters.length / 8 + 1) * 1024;
      // Inline PICFs already own IDs 1025 through 1024 + inlineCount.
      const reserved = header ? 0 : inlineCount;
      const used = pictures.length + 1 + reserved;
      for (let i = 0; i < used; i += 1024) clusters.u32(header ? 2 : 1).u32(Math.min(used - i, 1024));
      maxId = first + used;
      shapeCount += pictures.length + 1;
      return drawingGroup(pictures, header, first, header ? headerLength + 2 : total, reserved);
    }
    const body = build(this.body, false);
    const bands = this.headers.length ? build(this.headers, true) : undefined;
    const dgg = new Bytes().u16(0).u16(0xf006).u32(16 + clusters.length).u32(maxId)
      .u32(1 + clusters.length / 8).u32(shapeCount).u32(bands ? 2 : 1).add(clusters.bytes());
    if (this.images.size) dgg.add(container(0xf001, store, this.images.size).bytes());
    const drawings = container(0xf000, dgg);
    if (bands) drawings.add(bands.drawing);
    drawings.add(body.drawing);
    return {
      body: this.body.length ? body.positions : undefined,
      headers: bands?.positions,
      drawings: drawings.bytes(),
    };
  }
}
