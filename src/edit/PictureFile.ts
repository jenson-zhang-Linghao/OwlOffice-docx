import { browserImageMime, imageExtension, needsPicturePreview, pictureKind } from "../io/ImageFormat";
import { picturePreview } from "../io/image/PicturePreview";
import { hasTiffHeader, resolveImage } from "../io/docx/reader/drawing/RasterImage";
import { Drawing } from "../model/inline/Drawing";

export function fitImageSize(
  width: number,
  height: number,
  maxWidth: number,
  maxHeight: number,
): { width: number; height: number } {
  const w = Math.max(1, width);
  const h = Math.max(1, height);
  const scale = Math.min(1, Math.max(32, maxWidth) / w, Math.max(32, maxHeight) / h);
  return { width: w * scale, height: h * scale };
}

export function drawingFromSize(url: string, width: number, height: number, maxWidth: number, maxHeight: number): Drawing {
  const size = fitImageSize(width, height, maxWidth, maxHeight);
  const drawing = new Drawing();
  drawing.url = url;
  drawing.sourceUrl = url;
  drawing.position = "inline";
  drawing.width = size.width;
  drawing.height = size.height;
  return drawing;
}

export async function drawingFromFile(file: File, maxWidth: number, maxHeight: number): Promise<Drawing> {
  const url = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("read image"));
    reader.onload = () => resolve(String(reader.result ?? ""));
    reader.readAsDataURL(file);
  });
  const base64 = url.slice(url.indexOf(",") + 1);
  const suffix = imageExtension(file.name.split(".").pop() ?? "");
  const mimeKind = imageExtension(file.type);
  const custom = ["tiff", "dib", "emf", "wmf"];
  const hint = custom.includes(suffix) || needsPicturePreview(suffix) || !file.type.startsWith("image/") ? suffix : mimeKind;
  const kind = hasTiffHeader(base64) ? "tiff" : pictureKind(hint, base64);
  const deferred = needsPicturePreview(kind);
  const resolved = browserImageMime(kind) || custom.includes(kind) || deferred
    ? resolveImage(kind, base64) : { display: url, source: url };
  const { source } = resolved;
  const { display, size } = deferred ? await picturePreview(kind, base64) : resolved;
  if (!display) throw new Error("decode image");
  if (size) {
    const drawing = drawingFromSize(display, size.width, size.height, maxWidth, maxHeight);
    drawing.sourceUrl = source;
    return drawing;
  }
  const image = new Image();
  await new Promise<void>((resolve, reject) => {
    image.onload = () => resolve();
    image.onerror = () => reject(new Error("decode image"));
    image.src = display;
  });
  const drawing = drawingFromSize(display, image.naturalWidth || 320, image.naturalHeight || 240, maxWidth, maxHeight);
  drawing.sourceUrl = kind === "svg" ? svgFallback(image, drawing) ?? source : source;
  return drawing;
}

// Older Word readers use this PNG. The SVG itself stays in the drawing extension.
function svgFallback(image: HTMLImageElement, drawing: Drawing): string | undefined {
  const canvas = document.createElement("canvas");
  const scale = Math.min(2, 2048 / Math.max(drawing.width, drawing.height));
  canvas.width = Math.max(1, Math.round(drawing.width * scale));
  canvas.height = Math.max(1, Math.round(drawing.height * scale));
  try {
    const ctx = canvas.getContext("2d");
    if (!ctx) return;
    ctx.drawImage(image, 0, 0, canvas.width, canvas.height);
    return canvas.toDataURL("image/png");
  } catch {
    return;
  }
}
