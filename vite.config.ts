import { imageLicenses } from "./image-licenses";
import { resolve } from "node:path";
import { defineConfig } from "vitest/config";

export default defineConfig({
  plugins: [imageLicenses()],
  build: {
    rollupOptions: {
      input: {
        editor: resolve(import.meta.dirname, "index.html"),
        aboutEnglish: resolve(import.meta.dirname, "en/about/index.html"),
        about: resolve(import.meta.dirname, "about/index.html"),
      },
    },
  },
  test: {
    environment: "happy-dom",
    include: ["tests/**/*.test.ts"],
  },
});
