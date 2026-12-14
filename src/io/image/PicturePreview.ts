import { base64ToBytes } from "../docx/reader/drawing/RasterImage";
import { checkSize, type DecodedImage } from "./DecodedImage";

async function decode(kind: string, bytes: Uint8Array<ArrayBuffer>): Promise<DecodedImage> {
  const module = kind === "heic" || kind === "heif"
    ? await import("./Heif.worker?worker&inline")
    : await import("./Jpeg2000.worker?worker&inline");
  const worker = new module.default();
  let timer: number | undefined;
  try {
    return await new Promise<DecodedImage>((resolve, reject) => {
      const fail = () => reject(new Error("Cannot decode " + kind));
      timer = window.setTimeout(fail, 30000);
      worker.onmessage = (event: MessageEvent<DecodedImage | null>) => event.data ? resolve(event.data) : fail();
      worker.onerror = fail;
      worker.onmessageerror = fail;
      worker.postMessage(bytes, [bytes.buffer]);
    });
  } finally {
    window.clearTimeout(timer);
    worker.terminate();
  }
}

// Decode one still image off the UI thread. Only the preview is rasterized for display.
export async function picturePreview(kind: string, base64: string) {
  if (base64.length > 90_000_000) throw new Error("Image too large");
  const { width, height, data } = await decode(kind, base64ToBytes(base64));
  checkSize(width, height);
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  try {
    const context = canvas.getContext("2d");
    if (!context) throw new Error("Missing image canvas");
    context.putImageData(new ImageData(data, width, height), 0, 0);
    const display = canvas.toDataURL("image/png");
    if (!display.startsWith("data:image/png;base64,")) throw new Error("Cannot render image");
    return { display, size: { width, height } };
  } finally {
    canvas.width = canvas.height = 0;
  }
}
