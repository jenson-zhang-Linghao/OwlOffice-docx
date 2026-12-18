import JSZip from "jszip";
import { t } from "../ui/locale";

export interface LocalHandle {
  getFile(): Promise<File>;
  requestPermission(options: { mode: "readwrite" }): Promise<PermissionState>;
  createWritable(options: { mode: "exclusive" }): Promise<Pick<FileSystemWritableFileStream, "write" | "close" | "abort">>;
}

type Picker = (options: {
  multiple: false;
  types: { description: string; accept: Record<string, string[]> }[];
}) => Promise<LocalHandle[]>;

export function localPicker(): Picker | undefined {
  const picker = (window as Window & { showOpenFilePicker?: Picker }).showOpenFilePicker;
  return typeof picker === "function" ? picker.bind(window) : undefined;
}

export function matchingFormat(name: string, legacy: boolean): boolean {
  return legacy ? /\.doc$/i.test(name) : /\.docx$/i.test(name);
}

async function unsafeParts(bytes: ArrayBuffer): Promise<boolean> {
  const zip = await JSZip.loadAsync(bytes);
  return Object.keys(zip.files).some(path =>
    /(^|\/)(embeddings|activeX|charts|diagrams|_xmlsignatures)\/|vbaProject\.bin$/i.test(path))
    || /macroEnabled|vbaProject/i.test(await zip.file("[Content_Types].xml")?.async("text") ?? "");
}

function equal(a: ArrayBuffer, b: ArrayBuffer): boolean {
  if (a.byteLength !== b.byteLength) return false;
  const left = new Uint8Array(a);
  const right = new Uint8Array(b);
  for (let i = 0; i < left.length; i++) if (left[i] !== right[i]) return false;
  return true;
}

/** Only bound after a successful picker import. The handle never enters draft storage. */
export class OriginalFile {
  constructor(
    private readonly handle: LocalHandle,
    private baseline: ArrayBuffer,
    public position: string,
  ) {}

  private async checkDisk(expected = this.baseline): Promise<void> {
    const disk = await this.handle.getFile();
    if (disk.size !== expected.byteLength || !equal(await disk.arrayBuffer(), expected)) {
      throw new Error(t("原文件已在其他位置修改，请下载副本或重新打开。"));
    }
  }

  async replace(
    position: string,
    legacy: boolean,
    generate: () => Promise<File>,
    current: () => boolean,
  ): Promise<void> {
    if (await this.handle.requestPermission({ mode: "readwrite" }) !== "granted") {
      throw new Error(t("未获得原文件的写入权限。"));
    }
    const checkSession = () => {
      if (!current()) throw new Error(t("文档已变化，请重新确认写回。"));
    };
    if (!legacy && await unsafeParts(this.baseline)) {
      throw new Error(t("原文件含有可能丢失的复杂内容，仅支持下载副本。"));
    }
    await this.checkDisk();
    checkSession();
    const file = await generate();
    const bytes = await file.arrayBuffer();
    checkSession();
    const stream = await this.handle.createWritable({ mode: "exclusive" });
    try {
      await stream.write(file);
      // Recheck after staging and before committing, including same-size edits.
      await this.checkDisk();
      checkSession();
      await stream.close();
    } catch (error) {
      try { await stream.abort(); } catch { /* May already be closed. */ }
      throw error;
    }
    await this.checkDisk(bytes);
    this.baseline = bytes;
    this.position = position;
  }
}
