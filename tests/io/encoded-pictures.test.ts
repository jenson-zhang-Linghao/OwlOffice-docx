import { afterEach, describe, expect, it, vi } from "vitest";
import { drawingFromFile } from "../../src/edit/PictureFile";
import { DocxPackage } from "../../src/io/docx/ooxml/DocxPackage";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { base64ToBytes } from "../../src/io/docx/reader/drawing/RasterImage";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { pictureKind, PICTURE_ACCEPT } from "../../src/io/ImageFormat";
import { decodeHeif } from "../../src/io/image/Heif";
import { decodeJpeg2000 } from "../../src/io/image/Jpeg2000";
import * as preview from "../../src/io/image/PicturePreview";
import { GRAY, HEIC, J2K, JP2 } from "../fixtures/encoded-pictures";

afterEach(() => vi.restoreAllMocks());

describe("HEIF 和 JPEG 2000", () => {
  it.each([["heic", HEIC], ["jp2", JP2], ["j2c", J2K]])("%s 解码得到原始尺寸和左右两侧的颜色", async (kind, data) => {
    expect(pictureKind("bin", data)).toBe(kind);
    const bytes = base64ToBytes(data);
    const result = kind === "heic" ? await decodeHeif(bytes) : decodeJpeg2000(bytes);
    expect(result.width).toBe(64);
    expect(result.height).toBe(32);
    for (const y of [0, 31]) {
      const left = y * 64 * 4;
      const right = left + 63 * 4;
      expect(result.data[left]).toBeGreaterThan(230);
      expect(result.data[left + 1]).toBeLessThan(25);
      expect(result.data[right + 1]).toBeGreaterThan(230);
      expect(result.data[right]).toBeLessThan(25);
      expect(result.data[right + 3]).toBe(255);
    }
  });

  it("正确展开灰度通道", () => {
    const result = decodeJpeg2000(base64ToBytes(GRAY));
    expect(Array.from(result.data.slice(0, 4))).toEqual([76, 76, 76, 255]);
  });

  it("在解码前拒绝损坏的容器、过大的尺寸及零尺寸瓦片", () => {
    const bytes = base64ToBytes(J2K);
    const view = new DataView(bytes.buffer);
    view.setUint32(24, 0);
    expect(() => decodeJpeg2000(bytes)).toThrow();
    view.setUint32(8, 50000);
    expect(() => decodeJpeg2000(bytes)).toThrow(/oversized/);
    expect(() => decodeJpeg2000(base64ToBytes(JP2).slice(0, 50))).toThrow();
  });

  it.each([["heic", HEIC, "heic"], ["heif", HEIC, "heif"], ["jp2", JP2, "jp2"], ["j2k", J2K, "j2c"]])(
    "插入 .%s 时保留原图，并按预览比例缩放", async (ext, data, kind) => {
      expect(PICTURE_ACCEPT).toContain("." + ext);
      const mock = vi.spyOn(preview, "picturePreview").mockResolvedValue({
        display: "data:image/png;base64,AAAA", size: { width: 64, height: 32 },
      });
      const drawing = await drawingFromFile(new File([base64ToBytes(data)], "image." + ext), 32, 32);
      expect(mock).toHaveBeenCalledWith(kind, data);
      expect(drawing).toMatchObject({
        width: 32, height: 16, url: "data:image/png;base64,AAAA", sourceUrl: `data:image/${kind};base64,${data}`,
      });
    });

  it("相同媒体只解码一次，损坏的图片不阻断打开，导出保留原件", async () => {
    const mock = vi.spyOn(preview, "picturePreview")
      .mockResolvedValueOnce({ display: "data:image/png;base64,AAAA", size: { width: 64, height: 32 } })
      .mockRejectedValueOnce(new Error("bad image"));
    const runs = ["one", "one", "two"].map(id =>
      `<w:r><w:pict><v:shape style="width:48pt;height:24pt"><v:imagedata r:id="${id}"/></v:shape></w:pict></w:r>`).join("");
    const input = DocxPackage.fromParts({
      texts: {
        "word/document.xml": `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
          xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <w:body><w:p>${runs}</w:p></w:body></w:document>`,
        "word/_rels/document.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="one" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/a.heic"/>
          <Relationship Id="two" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/b.jp2"/>
          </Relationships>`,
      },
      media: { "word/media/a.heic": HEIC, "word/media/b.jp2": "AAAA", "word/media/unused.jp2": JP2 },
    });
    const doc = await new DocxReader().read(await input.generate());
    const pictures = doc.paragraphs.toArray()[0].blocks.filter(b => b.drawing).map(b => b.drawing!);
    expect(mock).toHaveBeenCalledTimes(2);
    expect(pictures.map(p => p.url)).toEqual(["data:image/png;base64,AAAA", "data:image/png;base64,AAAA", undefined]);
    const saved = await DocxPackage.open(await new DocxWriter().write(doc));
    expect(saved.mediaBase64("word/media/image1.heic")).toBe(HEIC);
    expect(saved.mediaBase64("word/media/image3.jp2")).toBe("AAAA");
  });
});
