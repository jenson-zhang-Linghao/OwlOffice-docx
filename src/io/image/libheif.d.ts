declare module "libheif-js/libheif-wasm/libheif-bundle.mjs" {
  interface HeifImage {
    get_width(): number;
    get_height(): number;
    is_primary(): boolean;
    display(image: { width: number; height: number; data: Uint8ClampedArray },
      callback: (result: unknown) => void): void;
    free(): void;
  }
  interface HeifDecoder {
    decoder: unknown;
    decode(bytes: Uint8Array): HeifImage[];
  }
  export default function init(): {
    HeifDecoder: new () => HeifDecoder;
    heif_context_free(context: unknown): void;
  };
}
