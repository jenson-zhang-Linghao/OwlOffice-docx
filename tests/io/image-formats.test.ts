import { DEFLATE, GROUP3, GROUP4, LZW, MULTI, ROTATED } from "../fixtures/tiff";
import { readInlinePicture } from "../../src/io/doc/DocPictures";
import { drawingFromFile } from "../../src/edit/PictureFile";
import { describe, expect, it } from "vitest";
import { Drawing } from "../../src/model/inline/Drawing";
import { Document } from "../../src/model/document/Document";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Block } from "../../src/model/block/Block";
import { DocxPackage } from "../../src/io/docx/ooxml/DocxPackage";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { base64ToBytes, bytesToBase64, resolveImage } from "../../src/io/docx/reader/drawing/RasterImage";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const V = "urn:schemas-microsoft-com:vml";
const WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

describe("图片格式", () => {
  it("SVG 和浏览器原生格式直接作为图片地址", () => {
    const svg = bytesToBase64(new TextEncoder().encode("<svg xmlns='http://www.w3.org/2000/svg'/>"));
    const resolved = resolveImage("svg", svg);
    expect(resolved.display).toBe(`data:image/svg+xml;base64,${svg}`);
    expect(resolved.source).toBe(resolved.display);
  });

  it("EMF 里的位图抽出来显示，写回仍用原来的 EMF", () => {
    const emf = emfWithRedSquare();
    const resolved = resolveImage("emf", emf);
    expect(resolved.source).toBe(`data:image/emf;base64,${emf}`);
    expect(resolved.display?.startsWith("data:image/bmp;base64,")).toBe(true);
    expect(bmpSize(resolved.display!)).toEqual({ width: 2, height: 2 });
    expect(bmpPixel(resolved.display!, 0, 1)).toEqual([0, 0, 255]);
  });

  it("EMF+ Dual 可以从备用 GDI 记录恢复位图，单独的 EMF+ 不回退到局部纹理", () => {
    const bytes = base64ToBytes(emfPlusWithBitmap(0x40ff));
    const view = new DataView(bytes.buffer);
    const at = 88 + view.getUint32(92, true);
    for (const field of [40, 44, 72, 76]) view.setUint32(at + field, 2, true);
    view.setUint32(at + 68, 0xcc0020, true);
    expect(resolveImage("emf", bytesToBase64(bytes)).display).toBeUndefined();
    view.setUint16(106, 1, true);
    const resolved = resolveImage("emf", bytesToBase64(bytes));
    const svg = atob(resolved.display!.split(",")[1]);
    expect(svg).toContain('<image x="0" y="0" width="2" height="2"');
    expect(svg).toContain("data:image/bmp;base64,");
    expect(resolved.source).toBe("data:image/emf;base64," + bytesToBase64(bytes));
  });

  it("优先回放 EMF+ 绘图记录，保留原件并跳过文件里的纹理位图", () => {
    const emf = emfPlusWithBitmap(0x400a);
    const resolved = resolveImage("emf", emf);
    expect(resolved.source).toBe(`data:image/emf;base64,${emf}`);
    expect(resolved.display).toMatch(/^data:image\/svg\+xml;base64,/);
    const svg = atob(resolved.display!.split(",")[1]);
    expect(svg).toContain('viewBox="0 0 20 10"');
    expect(svg).toContain('<rect x="2" y="3" width="8" height="4" fill="#00ff00ff"/>');
    expect(resolveImage("emf", emfPlusWithBitmap(0x40ff)).display).toBeUndefined();
  });

  it.each(["wmf", "emf"] as const)("纯矢量 %s 预览还原画刷和坐标，并保留原件", async (kind) => {
    // 32 × 32 canvas with a red brush, rectangle and additional drawing records.
    const data = kind === "wmf"
      ? "AQAJAAADQAAAAAEACgAAAAAABAAAAAMBCAAFAAAACwIAAAAABQAAAAwCIAAgAAcAAAD8AgAA/wAAAAAABAAAAC0BAAAHAAAAGwQgACAAAAAAAAoAAAAkAwMAAAAAABAAAAAQABAABQAAABQCAAAMAAUAAAATAhQADAADAAAAAAA="
      : "AQAAAFgAAAAAAAAAAAAAAB8AAAAfAAAAAAAAAAAAAABPAwAATwMAACBFTUYAAAEAwAAAAAYAAAACAAAAAAAAAAAAAAAAAAAAgAcAADgEAAD8AQAAHgEAACcAAAAYAAAAAQAAAAAAAAD/AAAAAAAAACUAAAAMAAAAAQAAACsAAAAYAAAAAAAAAAAAAAAgAAAAIAAAACoAAAAYAAAACgAAAAoAAAASAAAAEgAAAA4AAAAUAAAAAAAAAAAAAAAUAAAA";
    const resolved = resolveImage(kind, data);
    expect(resolved.display).toMatch(/^data:image\/svg\+xml;base64,/);
    const svg = atob(resolved.display!.split(",")[1]);
    expect(svg).toContain('viewBox="0 0 32 32"');
    expect(svg).toContain('<rect x="0" y="0" width="32" height="32" fill="#ff0000"');
    if (kind === "wmf") {
      expect(svg).toContain('<polygon points="0 0 16 0 16 16"');
      expect(svg).toContain('d="M12 0 L12 20"');
    } else {
      expect(svg).toContain('<ellipse cx="14" cy="14" rx="4" ry="4"');
    }
    const image = new Drawing();
    image.url = resolved.display;
    image.sourceUrl = resolved.source;
    const saved = await savePicture(image);
    expect(saved.mediaBase64(`word/media/image1.${kind}`)).toBe(data);
    expect(saved.xml("word/document.xml")).not.toContain("svgBlip");
    const broken = bytesToBase64(base64ToBytes(data).slice(0, -3));
    expect(resolveImage(kind, broken).display).toBeUndefined();
  });

  it("未压缩 TIFF 转成可显示的位图", () => {
    const tiff = tiffRedPixel();
    const resolved = resolveImage("tiff", tiff);
    expect(resolved.source).toContain("image/tiff");
    expect(bmpSize(resolved.display!)).toEqual({ width: 1, height: 1 });
    expect(bmpPixel(resolved.display!, 0, 0)).toEqual([0, 0, 255]);
  });

  it.each([LZW, DEFLATE, MULTI])("压缩 TIFF 读取首帧并保留完整原图 %#", (data) => {
    const resolved = resolveImage("tif", data);
    expect(resolved.source).toBe(`data:image/tiff;base64,${data}`);
    expect(bmpSize(resolved.display!)).toEqual({ width: 16, height: 8 });
    expect(bmpPixel(resolved.display!, 0, 0)).toEqual([0, 0, 255]);
    expect(bmpPixel(resolved.display!, 15, 7)).toEqual([0, 255, 0]);
  });

  it.each([GROUP3, GROUP4])("CCITT 传真图保留黑白极性 %#", (data) => {
    const resolved = resolveImage("tiff", data);
    expect(bmpBytes(resolved.display!)[28]).toBe(1);
    expect(bmpPixel(resolved.display!, 0, 0)).toEqual([0, 0, 0]);
    expect(bmpPixel(resolved.display!, 15, 7)).toEqual([255, 255, 255]);
  });

  it("没有 MIME 和扩展名时按文件头识别，按旋转后的尺寸插入", async () => {
    const drawing = await drawingFromFile(new File([base64ToBytes(ROTATED)], "scan"), 100, 100);
    expect(drawing).toMatchObject({ width: 8, height: 16, sourceUrl: `data:image/tiff;base64,${ROTATED}` });
    expect(bmpPixel(drawing.url!, 0, 0)).toEqual([0, 0, 255]);
    expect(bmpPixel(drawing.url!, 0, 15)).toEqual([0, 255, 0]);
  });

  it("DOC 内嵌的 TIFF 记录与 DOCX 共用解码器", async () => {
    const data = base64ToBytes(LZW);
    const picture = await docPicture(data, 0xf029, 0x6e4, 17);
    expect(picture?.sourceUrl).toBe(`data:image/tiff;base64,${LZW}`);
    expect(bmpPixel(picture!.url!, 0, 0)).toEqual([0, 0, 255]);
  });

  it.each([[0x7a8, 17], [0x7a9, 33]])("DOC 的 DIB 记录支持不同长度的标识符 %#", async (instance, prefix) => {
    const dib = redDib();
    const drawing = await docPicture(dib, 0xf01f, instance, prefix);
    expect(drawing?.url).toMatch(/^data:image\/bmp;base64,/);
    expect(bmpPixel(drawing!.url!, 1, 0)).toEqual([0, 0, 255]);
    expect(bmpBytes(drawing!.sourceUrl!).slice(14)).toEqual(dib);
    const saved = await savePicture(drawing!);
    expect(saved.xml("[Content_Types].xml")).toContain('Extension="bmp" ContentType="image/bmp"');
    expect(base64ToBytes(saved.mediaBase64("word/media/image1.bmp")!).slice(14)).toEqual(dib);
  });

  it("无 MIME 的 DIB 插入时补齐 BMP 文件头，拒绝截断的数据", async () => {
    const dib = redDib();
    const drawing = await drawingFromFile(new File([dib], "logo.DIB"), 100, 100);
    expect(drawing).toMatchObject({ width: 2, height: 2 });
    expect(bmpPixel(drawing.url!, 1, 1)).toEqual([0, 0, 255]);
    await expect(drawingFromFile(new File([dib.slice(0, 51)], "bad.dib"), 100, 100)).rejects.toThrow();
  });

  it.each([
    ["avif", "avif", "image/avif"], ["ico", "ico", "image/x-icon"],
    ["jfif", "jpg", "image/jpeg"], ["heic", "heic", "image/heic"],
    ["heif", "heif", "image/heif"], ["jp2", "jp2", "image/jp2"],
  ])("保存 %s 时使用匹配的扩展名和内容类型", async (input, ext, mime) => {
    const drawing = new Drawing();
    const resolved = resolveImage(input, "AAAA");
    drawing.sourceUrl = resolved.source;
    drawing.url = resolved.display;
    const saved = await savePicture(drawing);
    expect(saved.mediaBase64(`word/media/image1.${ext}`)).toBe("AAAA");
    expect(saved.xml("[Content_Types].xml")).toContain(`Extension="${ext}" ContentType="${mime}"`);
  });

  it("EMF+ 生成的 SVG 预览不当作独立的矢量原件写入", async () => {
    const drawing = new Drawing();
    const emf = emfPlusWithBitmap(0x400a);
    const resolved = resolveImage("emf", emf);
    drawing.sourceUrl = resolved.source;
    drawing.url = resolved.display;
    const saved = await savePicture(drawing);
    expect(saved.mediaBase64("word/media/image1.emf")).toBe(emf);
    expect(saved.xml("word/document.xml")).not.toContain("svgBlip");
  });

  it("损坏、尺寸过大或不支持的 TIFF 仅保留原件，直接插入时报告失败", async () => {
    const huge = base64ToBytes(tiffRedPixel());
    new DataView(huge.buffer).setUint32(18, 0xffffffff, true);
    const unknown = base64ToBytes(tiffRedPixel());
    new DataView(unknown.buffer).setUint16(54, 54321, true);
    for (const data of [bytesToBase64(huge), bytesToBase64(unknown), LZW.slice(0, 32)]) {
      expect(resolveImage("tiff", data)).toEqual({ source: `data:image/tiff;base64,${data}` });
      await expect(drawingFromFile(new File([base64ToBytes(data)], "bad.TIF"), 100, 100)).rejects.toThrow();
    }
  });

  it("VML 和 Choice 里的绘图能读取，写回保留 SVG 原图和 PNG 兼容预览", async () => {
    const pack = DocxPackage.fromParts({
      texts: {
        "word/document.xml": `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:v="${V}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:mc="${MC}" xmlns:asvg="${ASVG}">
  <w:body>
    <w:p>
      <w:r>
        <w:pict>
          <v:shape style="width:72pt;height:36pt">
            <v:imagedata r:id="rId4"/>
          </v:shape>
        </w:pict>
      </w:r>
    </w:p>
    <w:p>
      <mc:AlternateContent>
        <mc:Choice Requires="asvg">
          <w:r>
            <w:drawing>
              <wp:inline>
                <wp:extent cx="952500" cy="952500"/>
                <a:graphic><a:graphicData><a:blip r:embed="rId5"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rId6"/></a:ext></a:extLst></a:blip></a:graphicData></a:graphic>
              </wp:inline>
            </w:drawing>
          </w:r>
        </mc:Choice>
        <mc:Fallback><w:r><w:t>旧图</w:t></w:r></mc:Fallback>
      </mc:AlternateContent>
    </w:p>
  </w:body>
</w:document>`,
        "word/_rels/document.xml.rels": `<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.svg"/>
</Relationships>`,
      },
      media: {
        "word/media/image1.png": PNG,
        "word/media/image1.svg": bytesToBase64(new TextEncoder().encode("<svg xmlns='http://www.w3.org/2000/svg'/>")),
      },
    });
    const document = new DocxReader().readPackage(pack);
    const pict = document.paragraphs.toArray()[0].blocks[0].drawing;
    expect(pict?.width).toBeCloseTo(96, 3);
    expect(pict?.height).toBeCloseTo(48, 3);
    expect(pict?.url?.startsWith("data:image/png;base64,")).toBe(true);
    const svg = document.paragraphs.toArray()[1].blocks[0].drawing;
    expect(svg?.url?.startsWith("data:image/svg+xml;base64,")).toBe(true);
    expect(svg?.sourceUrl?.startsWith("data:image/png;base64,")).toBe(true);
    expect(document.paragraphs.toArray()[1].getFullText()).toBe("");
    const saved = await DocxPackage.open(await new DocxWriter().write(document));
    expect(saved.xml("word/document.xml")).toContain("asvg:svgBlip");
    expect(saved.xml("[Content_Types].xml")).toContain("image/svg+xml");
    const reopened = new DocxReader().readPackage(saved);
    const restored = reopened.paragraphs.toArray()[1].blocks[0].drawing!;
    expect(restored.url).toBe(svg!.url);
    expect(restored.sourceUrl).toBe(svg!.sourceUrl);
  });

  it("写回优先保存原始 EMF，而不是抽出来的位图", async () => {
    const document = new Document();
    const paragraph = new Paragraph(1);
    const block = new Block();
    const drawing = new Drawing();
    drawing.width = 20;
    drawing.height = 10;
    drawing.url = "data:image/bmp;base64,Qk0=";
    drawing.sourceUrl = "data:image/emf;base64,AAAA";
    block.drawing = drawing;
    paragraph.addBlock(block);
    document.addParagraph(paragraph);
    const pack = await DocxPackage.open(await new DocxWriter().write(document));
    expect(pack.has("word/media/image1.emf")).toBe(true);
    expect(pack.xml("[Content_Types].xml")).toContain('Extension="emf"');
    expect(pack.xml("[Content_Types].xml")).toContain("image/x-emf");
  });
});

function docPicture(data: Uint8Array, type: number, instance: number, prefix: number) {
  const stream = new Uint8Array(68 + 8 + 8 + prefix + data.length);
  const view = new DataView(stream.buffer);
  view.setUint32(0, stream.length, true);
  view.setUint16(4, 68, true);
  view.setUint16(6, 0x64, true);
  view.setUint16(70, 0xf004, true);
  view.setUint16(76, instance << 4, true);
  view.setUint16(78, type, true);
  view.setUint32(80, data.length + prefix, true);
  stream.set(data, 84 + prefix);
  return readInlinePicture(stream, new Uint8Array(), 0);
}

async function savePicture(drawing: Drawing): Promise<DocxPackage> {
  const document = new Document();
  const paragraph = new Paragraph(1);
  const block = new Block();
  block.drawing = drawing;
  paragraph.addBlock(block);
  document.addParagraph(paragraph);
  return DocxPackage.open(await new DocxWriter().write(document));
}

function emfPlusWithBitmap(type: number): string {
  const plus = (type: number, flags: number, data: Uint8Array) => {
    const record = new Uint8Array(12 + data.length);
    const view = new DataView(record.buffer);
    view.setUint16(0, type, true);
    view.setUint16(2, flags, true);
    view.setUint32(4, record.length, true);
    view.setUint32(8, data.length, true);
    record.set(data, 12);
    return record;
  };
  const rect = new Uint8Array(24);
  const shape = new DataView(rect.buffer);
  shape.setUint32(0, 0xff00ff00, true);
  shape.setUint32(4, 1, true);
  [2, 3, 8, 4].forEach((v, i) => shape.setFloat32(8 + i * 4, v, true));
  const records = [plus(0x4001, 0, new Uint8Array(16)), plus(type, 0x8000, rect), plus(0x4002, 0, new Uint8Array())];
  const commentSize = 16 + records.reduce((size, record) => size + record.length, 0);
  const bitmapFile = Uint8Array.from(atob(emfWithRedSquare()), (ch) => ch.charCodeAt(0));
  const file = new Uint8Array(bitmapFile.length + commentSize);
  file.set(bitmapFile.subarray(0, 88));
  file.set(bitmapFile.subarray(88), 88 + commentSize);
  const header = new DataView(file.buffer);
  header.setInt32(16, 20, true);
  header.setInt32(20, 10, true);
  header.setUint32(40, 0x464d4520, true);
  header.setUint32(48, file.length, true);
  header.setUint32(88, 70, true);
  header.setUint32(92, commentSize, true);
  header.setUint32(96, commentSize - 12, true);
  header.setUint32(100, 0x2b464d45, true);
  let at = 104;
  for (const record of records) {
    file.set(record, at);
    at += record.length;
  }
  return bytesToBase64(file);
}

function redDib() {
  const dib = new Uint8Array(56);
  const view = new DataView(dib.buffer);
  view.setUint32(0, 40, true);
  view.setInt32(4, 2, true);
  view.setInt32(8, 2, true);
  view.setUint16(12, 1, true);
  view.setUint16(14, 24, true);
  for (const at of [40, 43, 48, 51]) {
    dib[at + 2] = 255;
  }
  return dib;
}

function emfWithRedSquare(): string {
  const dib = redDib();
  const record = new Uint8Array(136);
  const rec = new DataView(record.buffer);
  rec.setUint32(0, 81, true);
  rec.setUint32(4, 136, true);
  rec.setUint32(48, 80, true);
  rec.setUint32(52, 40, true);
  rec.setUint32(56, 120, true);
  rec.setUint32(60, 16, true);
  record.set(dib, 80);
  const file = new Uint8Array(88 + 136 + 8);
  const head = new DataView(file.buffer);
  head.setUint32(0, 1, true);
  head.setUint32(4, 88, true);
  file.set(record, 88);
  head.setUint32(88 + 136, 14, true);
  head.setUint32(88 + 136 + 4, 8, true);
  return bytesToBase64(file);
}

function tiffRedPixel(): string {
  const file = new Uint8Array(125);
  const view = new DataView(file.buffer);
  file[0] = 0x49;
  file[1] = 0x49;
  view.setUint16(2, 42, true);
  view.setUint32(4, 8, true);
  view.setUint16(8, 9, true);
  const tags: Array<[number, number, number, number]> = [
    [256, 4, 1, 1],
    [257, 4, 1, 1],
    [258, 3, 1, 8],
    [259, 3, 1, 1],
    [262, 3, 1, 2],
    [273, 4, 1, 122],
    [277, 3, 1, 3],
    [278, 3, 1, 1],
    [279, 4, 1, 3],
  ];
  tags.forEach((tag, index) => {
    const at = 10 + index * 12;
    view.setUint16(at, tag[0], true);
    view.setUint16(at + 2, tag[1], true);
    view.setUint32(at + 4, tag[2], true);
    if (tag[1] === 3) {
      view.setUint16(at + 8, tag[3], true);
    } else {
      view.setUint32(at + 8, tag[3], true);
    }
  });
  file[122] = 255;
  return bytesToBase64(file);
}

function bmpBytes(dataUrl: string): Uint8Array {
  const binary = atob(dataUrl.slice(dataUrl.indexOf(",") + 1));
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function bmpSize(dataUrl: string): { width: number; height: number } {
  const bytes = bmpBytes(dataUrl);
  const view = new DataView(bytes.buffer);
  return { width: view.getInt32(18, true), height: Math.abs(view.getInt32(22, true)) };
}

function bmpPixel(dataUrl: string, x: number, yFromTop: number): number[] {
  const bytes = bmpBytes(dataUrl);
  const view = new DataView(bytes.buffer);
  const width = view.getInt32(18, true);
  const height = Math.abs(view.getInt32(22, true));
  const offset = view.getUint32(10, true);
  const depth = view.getUint16(28, true);
  const row = Math.ceil(width * depth / 32) * 4;
  const y = height - 1 - yFromTop;
  if (depth === 1) {
    const index = (bytes[offset + y * row + (x >> 3)] >> (7 - (x & 7))) & 1;
    return Array.from(bytes.subarray(54 + index * 4, 57 + index * 4));
  }
  const at = offset + y * row + x * 3;
  return [bytes[at], bytes[at + 1], bytes[at + 2]];
}
