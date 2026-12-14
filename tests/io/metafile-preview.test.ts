import { describe, expect, it } from "vitest";
import { base64ToBytes, bytesToBase64, resolveImage } from "../../src/io/docx/reader/drawing/RasterImage";

// Each 160 × 80 sample saves the drawing state, translates and clips a red rectangle,
// restores the state and draws the same blue Chinese label in a different text encoding.
const samples = {
  wmf: "AQAJAAADbAAAAAIAHAAAAAAABAAAAAMBCAAFAAAADAJQAKAABwAAAPwCAAD/AAAAAAAEAAAALQEAAAMAAAAeAAUAAAANAgUACgAHAAAAFgQUABgAAAAAAAcAAAAbBCAARgAAAAAABAAAACcB//8cAAAA+wLw/wAAAAAAALwCAAAAhgAAAADLzszlAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAAAAtAQEABQAAAAkCAAD/AA0AAAAyCigACAAMAAAAytvGsSa87MaxPDE+AwAAAAAA",
  emf: "AQAAAFgAAAAAAAAAAAAAAJ8AAABPAAAAAAAAAAAAAACJEAAARQgAACBFTUYAAAEAXAIAABQAAAADAAAAAAAAAAAAAAAAAAAAgAcAADgEAAD8AQAAHgEAACcAAAAYAAAAAQAAAAAAAAD/AAAAAAAAACUAAAAMAAAAAQAAACEAAAAIAAAAIwAAACAAAAAAAIA/AAAAAAAAAAAAAIA/AAAgQQAAoEAeAAAAGAAAAAAAAAAAAAAAGAAAABQAAAArAAAAGAAAAAAAAAAAAAAARgAAACAAAAAiAAAADAAAAP////9SAAAAaAAAAAIAAADw////AAAAAAAAAAAAAAAAvAIAAAAAAIYAAAAAi1tTTwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACUAAAAMAAAAAgAAABgAAAAMAAAAAAD/AFQAAABcAAAAAAAAAAAAAACfAAAATwAAAAEAAAAAAIA/AACAPwgAAAAoAAAACAAAAEwAAAAEAAAAAAAAAAAAAACgAAAAUAAAAAAAAAAuVWh5JgDAaGh5PAAxAD4AOwAAAAgAAAAbAAAAEAAAAFwAAAAIAAAAWQAAACQAAABcAAAACAAAAIYAAAAaAAAAAgAAAG4ADACGABoAWAAAACgAAABkAAAACAAAAIwAAAAgAAAAAwAAAIgAHgB6AB4AZAAWAD0AAAAIAAAAPAAAAAgAAAA/AAAAGAAAAFwAAAAIAAAAjAAAACAAAAAOAAAAFAAAAAAAAAAAAAAAFAAAAA==",
  plus: "AQAAAFgAAAAAAAAAAAAAAJ8AAABPAAAAAAAAAAAAAACJEAAARQgAACBFTUYAAAEA8AEAAAMAAAADAAAAAAAAAAAAAAAAAAAAgAcAADgEAAD8AQAAHgEAAEYAAACEAQAAeAEAAEVNRisBQAAAHAAAABAAAAACEMDbAAAAAGAAAABgAAAAJUAAABAAAAAEAAAABwAAAC1AAAAUAAAACAAAAAAAIEEAAKBAMkAAABwAAAAQAAAAAAAAAAAAAAAAAMBBAACgQQpAAIAkAAAAGAAAAAAA//8BAAAAAAAAAAAAAAAAAIxCAAAAQi9AAAAQAAAABAAAAAAAtEImQAAAEAAAAAQAAAAHAAAACEABBigAAAAcAAAAAhDA2wAAgEECAAAAAQAAAAAAAAACAAAAi1tTTxxAAYA4AAAALAAAAP8AAP//////CAAAAAAAAEEAACBCAAAWQwAAwEEuVWh5JgDAaGh5PAAxAD4ACEACAiwAAAAgAAAAAhDA2wAAAAAAAAAAAgAAAAAAgD8CEMDbAAAAAAAAAP8NQAJAHAAAABAAAAADAAAAXAAIAG4ADACGABoAGUACQCAAAAAUAAAABAAAAIYAGgCIAB4AegAeAGQAFgACQAAADAAAAAAAAAAOAAAAFAAAAAAAAAAAAAAAFAAAAA==",
};

function xml(url: string) {
  const svg = new TextDecoder().decode(base64ToBytes(url.split(",")[1]));
  return new DOMParser().parseFromString(svg, "image/svg+xml");
}

describe("图元文件中文标注与绘图状态", () => {
  it.each(["wmf", "emf", "plus"] as const)("%s 中文标注与局部裁剪互不干扰", (key) => {
    const kind = key === "wmf" ? "wmf" : "emf";
    const image = resolveImage(kind, samples[key]);
    expect(image.source).toBe(`data:image/${kind};base64,${samples[key]}`);
    expect(image.display).toMatch(/^data:image\/svg\+xml;base64,/);
    const doc = xml(image.display!);
    expect(doc.querySelector("parsererror")).toBeNull();
    const label = doc.querySelector("text")!;
    expect(label.textContent).toBe("售票&检票<1>");
    expect(label.closest("[font-family]")?.getAttribute("font-family")).toContain("宋体");
    expect(label.closest("[fill]")?.getAttribute("fill")).toMatch(/^#0000ff/);
    expect(label.closest("[transform]")?.getAttribute("transform")).toBe("matrix(1 0 0 1 0 0)");
    const box = Array.from(doc.querySelectorAll("rect")).find(el => el.getAttribute("fill")?.startsWith("#ff0000"))!;
    expect(box.closest("[transform]")?.getAttribute("transform")).toBe("matrix(1 0 0 1 10 5)");
    if (key !== "wmf") {
      const paths = Array.from(doc.querySelectorAll("path")).map(el => el.getAttribute("d")).join(" ");
      expect(paths).toContain("M92 8 L110 12 134 26");
      expect(paths).toContain("C136 30 122 30 100 22");
    }
    expect(box.closest("[clip-path]")).not.toBeNull();
    expect(box.closest("[clip-path]")).not.toBe(label.closest("[clip-path]"));
  });

  it("EMF 非法字符串偏移不跨记录读取，仍保留原件", () => {
    const bytes = base64ToBytes(samples.emf);
    const view = new DataView(bytes.buffer);
    for (let at = 0; at < bytes.length; at += view.getUint32(at + 4, true)) {
      if (view.getUint32(at, true) === 84) view.setUint32(at + 48, 0xffffffff, true);
    }
    const base64 = bytesToBase64(bytes);
    expect(resolveImage("emf", base64)).toEqual({ source: `data:image/emf;base64,${base64}` });
  });
});
