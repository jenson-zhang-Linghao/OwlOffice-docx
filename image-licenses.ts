import { readFileSync } from "node:fs";
import type { Plugin } from "vite";

// Vite's main bundle license report does not include inlined worker dependencies.
export function imageLicenses(): Plugin {
  return {
    name: "image-decoder-licenses",
    apply: "build",
    generateBundle() {
      const sources = [
        ["libheif-js", "https://github.com/catdad-experiments/libheif-js", "libheif-wasm/LICENSE"],
        ["jpeg2000", "https://github.com/runk/jpeg2000", "LICENCE"],
      ];
      const notices = sources.map(([name, url, file]) => {
        const read = (path: string) => readFileSync(new URL(`./node_modules/${name}/${path}`, import.meta.url), "utf8");
        const { version, license } = JSON.parse(read("package.json"));
        return `${name} ${version} (${license})\n${url}\n\n${read(file)}`;
      });
      this.emitFile({ type: "asset", fileName: "IMAGE-LICENSES.txt", source: notices.join("\n\n") });
    },
  };
}
