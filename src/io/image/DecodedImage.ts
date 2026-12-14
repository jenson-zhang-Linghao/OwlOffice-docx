export interface DecodedImage {
  width: number;
  height: number;
  data: Uint8ClampedArray<ArrayBuffer>;
}

export function checkSize(width: number, height: number): void {
  if (!Number.isInteger(width) || !Number.isInteger(height) || width < 1 || height < 1 ||
      width > 32767 || height > 32767 || width * height > 25_000_000) {
    throw new Error("Invalid or oversized image");
  }
}

export function serveDecoder(decode: (bytes: Uint8Array) => DecodedImage | Promise<DecodedImage>): void {
  self.onmessage = async (event: MessageEvent<Uint8Array>) => {
    try {
      const result = await decode(event.data);
      self.postMessage(result, { transfer: [result.data.buffer] });
    } catch {
      self.postMessage(null);
    }
  };
}
