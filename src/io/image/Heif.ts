import init from "libheif-js/libheif-wasm/libheif-bundle.mjs";
import { checkSize, type DecodedImage } from "./DecodedImage";

export async function decodeHeif(bytes: Uint8Array): Promise<DecodedImage> {
  const lib = init();
  const decoder = new lib.HeifDecoder();
  let images: ReturnType<typeof decoder.decode> = [];
  try {
    images = decoder.decode(bytes);
    const image = images.find(item => item.is_primary()) ?? images[0];
    if (!image) throw new Error("Missing HEIF image");
    const width = image.get_width(), height = image.get_height();
    checkSize(width, height);
    const result = { width, height, data: new Uint8ClampedArray(width * height * 4) };
    await new Promise<void>((resolve, reject) => {
      image.display(result, output => output ? resolve() : reject(new Error("Cannot decode HEIF")));
    });
    return result;
  } finally {
    for (const image of images) image.free();
    if (decoder.decoder) lib.heif_context_free(decoder.decoder);
  }
}
