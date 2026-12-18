import JSZip from "jszip";
import { describe, expect, it, vi } from "vitest";
import { OriginalFile, matchingFormat, type LocalHandle } from "../../src/app/OriginalFile";

function fixture(baseline = new Uint8Array([1, 2]).buffer) {
  let disk = baseline;
  let staged: ArrayBuffer;
  const stream = {
    write: vi.fn(async (file: File) => { staged = await file.arrayBuffer(); }),
    close: vi.fn(async () => { disk = staged; }),
    abort: vi.fn(async () => {}),
  };
  const handle = {
    getFile: async () => new File([disk], "test.doc"),
    requestPermission: vi.fn(async (): Promise<PermissionState> => "granted"),
    createWritable: vi.fn(async () => stream),
  } satisfies LocalHandle;
  const source = new OriginalFile(handle, baseline, "start");
  const generate = vi.fn(async () => new File([new Uint8Array([3, 4])], "test.doc"));
  const replace = (current = () => true) => source.replace("edit", true, generate, current);
  const external = () => { disk = new Uint8Array([1, 7]).buffer; };
  return { source, handle, stream, replace, generate, external, disk: () => Array.from(new Uint8Array(disk)) };
}

describe("standalone original file updates", () => {
  it("only binds matching DOC and DOCX extensions", () => {
    expect(matchingFormat("A.DOC", true)).toBe(true);
    expect(matchingFormat("A.docx", false)).toBe(true);
    expect(matchingFormat("A.doc", false)).toBe(false);
    expect(matchingFormat("A.docm", false)).toBe(false);
    expect(matchingFormat("A.docx", true)).toBe(false);
  });

  it("advances the baseline after verification so a second update works", async () => {
    const { replace, source, stream, disk } = fixture();
    await replace();
    expect(source.position).toBe("edit");
    expect(disk()).toEqual([3, 4]);
    await replace();
    expect(stream.close).toHaveBeenCalledTimes(2);
  });

  it("never opens a writer after permission denial or same-size external changes", async () => {
    const { handle, replace, generate, external } = fixture();
    handle.requestPermission.mockResolvedValueOnce("denied");
    await expect(replace()).rejects.toThrow(/权限/);
    external();
    await expect(replace()).rejects.toThrow(/其他位置/);
    expect(generate).not.toHaveBeenCalled();
    expect(handle.createWritable).not.toHaveBeenCalled();
  });

  it("aborts if another editor changes the file while bytes are being staged", async () => {
    const { replace, stream, external, disk, source } = fixture();
    stream.write.mockImplementationOnce(async () => external());
    await expect(replace()).rejects.toThrow(/其他位置/);
    expect(stream.abort).toHaveBeenCalledOnce();
    expect(stream.close).not.toHaveBeenCalled();
    expect(disk()).toEqual([1, 7]);
    expect(source.position).toBe("start");
  });

  it("aborts a stale session, preserving the old checkpoint", async () => {
    const { replace, stream, source } = fixture();
    let current = true;
    stream.write.mockImplementationOnce(async () => { current = false; });
    await expect(replace(() => current)).rejects.toThrow(/变化/);
    expect(stream.close).not.toHaveBeenCalled();
    expect(source.position).toBe("start");
  });

  it("keeps the old checkpoint if closing fails or verification reads different bytes", async () => {
    const { replace, stream, source } = fixture();
    stream.close.mockRejectedValueOnce(new Error("disk full"));
    await expect(replace()).rejects.toThrow("disk full");
    stream.close.mockResolvedValueOnce(undefined);
    await expect(replace()).rejects.toThrow(/其他位置/);
    expect(source.position).toBe("start");
  });

  it.each(["word/vbaProject.bin", "word/embeddings/object.bin", "word/charts/chart1.xml"])(
    "blocks complex DOCX parts before generating a replacement (%s)", async path => {
      const zip = new JSZip().file(path, "unsupported");
      const { source, generate, handle } = fixture(await zip.generateAsync({ type: "arraybuffer" }));
      await expect(source.replace("edit", false, generate, () => true)).rejects.toThrow(/复杂内容/);
      expect(handle.createWritable).not.toHaveBeenCalled();
    });
});
