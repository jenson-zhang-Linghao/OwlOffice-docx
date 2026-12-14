/** Preferred file extensions for media in DOCX and aliases returned by file pickers. */
const aliases = new Map([
  ["jpeg", "jpg"], ["jpe", "jpg"], ["jfif", "jpg"], ["pjpeg", "jpg"],
  ["svg+xml", "svg"], ["x-icon", "ico"], ["vnd.microsoft.icon", "ico"],
  ["x-bmp", "bmp"], ["x-ms-bmp", "bmp"], ["x-dib", "dib"],
  ["tif", "tiff"], ["x-tif", "tiff"], ["x-tiff", "tiff"],
  ["j2k", "j2c"], ["jpc", "j2c"], ["jpeg2000", "jp2"], ["x-jp2", "jp2"],
  ["x-emf", "emf"], ["x-wmf", "wmf"],
]);

const native = new Map([
  ["png", "image/png"], ["jpg", "image/jpeg"], ["gif", "image/gif"],
  ["bmp", "image/bmp"], ["webp", "image/webp"], ["svg", "image/svg+xml"],
  ["avif", "image/avif"], ["ico", "image/x-icon"],
]);

export function imageExtension(value: string): string {
  const key = value.toLowerCase().replace(/^(?:image\/|\.)/, "");
  return aliases.get(key) ?? key;
}

export function browserImageMime(ext: string): string | undefined {
  return native.get(imageExtension(ext));
}

export function imageContentType(ext: string): string {
  const kind = imageExtension(ext);
  if (kind === "emf" || kind === "wmf") return "image/x-" + kind;
  return native.get(kind) ?? "image/" + kind;
}

export function needsPicturePreview(kind: string): boolean {
  return ["heic", "heif", "jp2", "j2c"].includes(imageExtension(kind));
}

// The MIME field can be empty on mobile devices and for files pasted from a desktop.
export function pictureKind(ext: string, base64: string): string {
  const kind = imageExtension(ext);
  if (base64.startsWith("AAAADGpQICANCocK")) return "jp2";
  if (base64.startsWith("/0//UQ")) return "j2c";
  if (/^AAA[A-Za-z0-9+/]{13}/.test(base64)) {
    const header = atob(base64.slice(0, 16));
    if (header.slice(4, 8) === "ftyp") {
      const brand = header.slice(8);
      if (brand === "avif" || brand === "avis") return "avif";
      if (["heic", "heix", "hevc", "hevx", "mif1", "msf1"].includes(brand)) {
        if (kind === "heic" || kind === "heif" || kind === "avif") return kind;
        return brand.startsWith("he") ? "heic" : "heif";
      }
    }
  }
  return kind;
}

export const PICTURE_ACCEPT = [
  ...native.values(), ".jfif", ".avif", ".ico", "image/vnd.microsoft.icon",
  "image/heic", "image/heif", ".heic", ".heif", "image/jp2", "image/j2c", ".jp2", ".j2k", ".j2c", ".jpc",
  "image/tiff", ".tif", ".tiff", ".dib", ".emf", ".wmf",
].join(",");
