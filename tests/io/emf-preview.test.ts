import { describe, expect, it } from "vitest";
import { base64ToBytes, bytesToBase64, resolveImage } from "../../src/io/docx/reader/drawing/RasterImage";
import { metafilePreview } from "../../src/io/docx/reader/drawing/MetafilePreview";
import { readPen } from "../../src/io/docx/reader/drawing/EmfPlusObjects";
import { EmfRecord } from "../../src/io/docx/reader/drawing/EmfPlusRecords";

function words(...values: number[]) {
  const bytes = new Uint8Array(values.length * 4);
  const view = new DataView(bytes.buffer);
  values.forEach((v, i) => view.setUint32(i * 4, v, true));
  return bytes;
}

function join(...parts: Uint8Array[]) {
  const bytes = new Uint8Array(parts.reduce((total, p) => total + p.length, 0));
  let at = 0;
  for (const p of parts) {
    bytes.set(p, at);
    at += p.length;
  }
  return bytes;
}

function record(type: number, data: Uint8Array) {
  return join(words(type, 8 + data.length), data);
}

function emf(...records: Uint8Array[]) {
  const header = new Uint8Array(88);
  header.set(words(1, 88, 0, 0, 99, 99));
  const body = join(...records, record(14, words(0, 0, 20)));
  header.set(words(0x464d4520, 0x10000, 88 + body.length, records.length + 2), 40);
  return join(header, body);
}

function plus(type: number, flags: number, data: Uint8Array) {
  const padding = new Uint8Array((4 - data.length % 4) % 4);
  return join(words(type | flags << 16, 12 + data.length + padding.length, data.length), data, padding);
}

function plusFile(...records: Uint8Array[]) {
  const comment = join(words(0x2b464d45), plus(0x4001, 0, words(0xdbc01002, 0, 96, 96)),
    ...records, plus(0x4002, 0, words()));
  return bytesToBase64(emf(record(70, join(words(comment.length), comment))));
}

function svg(display: string | undefined) {
  expect(display).toMatch(/^data:image\/svg\+xml;base64,/);
  return atob(display!.split(",")[1]);
}

describe("EMF 图形预览", () => {
  it("压缩位图尺寸为零时从 PNG 读取大小，按三个目标点放置并保留原件", () => {
    const png = base64ToBytes("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");
    const image = () => plus(0x4008, 0x503, join(words(0xdbc01002, 1, 0, 0, 0, 0, 1), png));
    const draw = plus(0x401b, 0x4003, words(-1, 2, 0, 0, 0x3f800000, 0x3f800000, 3, 0x20001, 0x2000b, 0x160001));
    const original = plusFile(image(), draw);
    const result = resolveImage("emf", original);
    const preview = svg(result.display);
    expect(preview).toContain('width="1" height="1" href="data:image/png;base64,');
    expect(preview).toContain("matrix(10 0 0 20 1 2)");
    expect(result.source).toBe("data:image/emf;base64," + original);
    png.fill(255, 16, 20);
    expect(resolveImage("emf", plusFile(image(), draw)).display).toBeUndefined();
  });

  it("区域并集使用一条路径填充，拒绝缺少子节点的区域", () => {
    const rect = words(0x10000000, 0, 0, 0x3f800000, 0x3f800000);
    const region = (...parts: Uint8Array[]) => plus(0x4008, 0x401, join(words(0xdbc01002, 2, 2), ...parts));
    const fill = plus(0x4013, 0x8001, words(0x80808080));
    expect(svg(resolveImage("emf", plusFile(region(rect, rect), fill)).display)).toContain('M0 0h1v1h-1Z M0 0h1v1h-1Z');
    expect(resolveImage("emf", plusFile(region(rect), fill)).display).toBeUndefined();
  });

  it("识别描边式自定义箭头", () => {
    const path = words(0xdbc01002, 3, 0x4000, 0xfff0fff8, 0, 0xfff00008, 0x10100);
    const cap = join(words(0xdbc01002, 0, 2, 0, 0, 0, 0, 0, 0, 0x3f800000, 0, 0, 0, 0, path.length), path);
    const pen = join(words(0xdbc01002, 0, 0x1000, 0, 0x3f800000, cap.length), cap, words(0xdbc01002, 0, 0xff000000));
    expect(readPen(new EmfRecord(pen), () => "")?.end).toMatchObject({ stroke: true, scale: 1 });
  });

  it("支持设备坐标裁剪和复合多边形，拒绝不一致的点数", () => {
    const clip = record(75, words(48, 5, 32, 1, 1, 16, 1, 2, 21, 32, 1, 2, 21, 32));
    const shape = (n: number) => record(91, words(0, 0, 10, 10, 2, 6, 3, n, 0, 10, 0xa000a, 1, 2, 0x20002));
    const preview = metafilePreview("emf", emf(clip, shape(3)));
    expect(preview).toContain('x="1" y="2" width="20" height="30"');
    expect(preview).toContain('M0 0 10 0 10 10Z M1 0 2 0 2 2Z');
    expect(metafilePreview("emf", emf(clip, shape(4)))).toBeUndefined();
  });

  it("只合成配对的 XOR 和单色点阵掩码", () => {
    const xor = record(76, words(0, 0, 7, 7, 0, 0, 8, 8, 0x5a0049));
    const brush = record(94, words(1, 0, 36, 48, 84, 32, 0, 40, 8, 8, 0x10001, 0, 32, 0, 0, 0, 0,
      0, 0xffffff, 0x55, 0xaa, 0x55, 0xaa, 0x55, 0xaa, 0x55, 0xaa));
    const and = record(76, words(0, 0, 7, 7, 0, 0, 8, 8, 0xa000c9));
    const records = [xor, brush, record(37, words(1)), and, record(37, words(0x80000000))];
    expect(metafilePreview("emf", emf(...records, xor))).toContain('opacity="0.5"');
    expect(metafilePreview("emf", emf(...records))).toBeUndefined();
  });

  it("负目标高度的位图按纵向翻转显示", () => {
    const image = record(81, words(0, 0, 9, 9, 0, 10, 0, 0, 1, 1, 0, 0, 0, 0, 0, 0xcc0020, 10, -10));
    const preview = metafilePreview("emf", emf(image), () => "data:image/bmp;base64,AA==");
    expect(preview).toContain('y="0" width="10" height="10" transform="matrix(1 0 0 -1 0 10)"');
  });
});
