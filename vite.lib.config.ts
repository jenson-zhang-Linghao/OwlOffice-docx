import { imageLicenses } from "./image-licenses";
import { resolve } from "node:path";
import { defineConfig } from "vite";

export default defineConfig({
  plugins: [imageLicenses()],
  base: "./",
  publicDir: false,
  build: {
    outDir: "dist-lib",
    license: { fileName: "THIRD-PARTY.md" },
    lib: {
      entry: resolve(import.meta.dirname, "src/library-entry.ts"),
      formats: ["es"],
      fileName: "index",
      cssFileName: "style",
    },
  },
});
