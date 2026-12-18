import type { PageSetup } from "../../render/page/PageSetup";
import { currentLocale, t } from "../locale";
/**
 * 把已经画好的纸页送去打印。
 * 零尺寸的 iframe 在 Chrome 里会排出空白页；图片没解码完就 print() 也是空白页。
 */
export async function printImages(images: string[], setup: PageSetup): Promise<void> {
  if (!images.length) {
    return;
  }
  const widthPx = setup.widest, heightPx = setup.tallest;
  const rules = new Map<string, string>();
  const classes = images.map((_, index) => {
    const { width, height } = setup.at(index);
    const size = `${width * 25.4 / 96}mm ${height * 25.4 / 96}mm`;
    if (!rules.has(size)) rules.set(size, `paper${rules.size}`);
    return rules.get(size)!;
  });
  if (rules.size > 1 && !globalThis.CSS?.supports?.("page", "paper0") &&
      !window.confirm(t("浏览器可能无法保留混合纸张尺寸。请检查打印预览。继续打印吗？"))) return;
  const iframe = document.createElement("iframe");
  iframe.setAttribute("aria-hidden", "true");
  iframe.style.position = "fixed";
  iframe.style.left = "0";
  iframe.style.top = "0";
  iframe.style.zIndex = "30";
  iframe.style.width = `${Math.max(1, Math.ceil(widthPx))}px`;
  iframe.style.height = `${Math.max(1, Math.ceil(heightPx))}px`;
  iframe.style.border = "0";
  iframe.style.background = "#fff";
  document.body.appendChild(iframe);
  const doc = iframe.contentDocument;
  const win = iframe.contentWindow;
  if (!doc || !win) {
    iframe.remove();
    throw new Error(t("无法创建打印预览。"));
  }
  const sheet = [
    `@page { size: ${rules.keys().next().value}; margin: 0; }`,
    ...Array.from(rules, ([size, name]) => {
      const [width, height] = size.split(" ");
      return `@page ${name} { size: ${size}; margin: 0; } .${name} { page: ${name}; width: ${width}; height: ${height}; }`;
    }),
    "html, body { margin: 0; padding: 0; background: #fff; }",
    `img { display: block; page-break-after: always; break-after: page; }`,
    "img:last-child { page-break-after: auto; break-after: auto; }",
  ].join("");
  doc.open();
  doc.write(
    `<!DOCTYPE html><html lang="${currentLocale()}"><head><meta charset="utf-8"><title>${t("打印")}</title><style>${sheet}</style></head><body>${images
      .map((src, i) => `<img class="${classes[i]}" alt="" src="${src}">`)
      .join("")}</body></html>`,
  );
  doc.close();
  const remove = () => iframe.remove();
  win.addEventListener("afterprint", remove);
  try {
    await Promise.all([...doc.querySelectorAll("img")].map(async img => {
      if (img.decode) await img.decode();
      else if (!img.complete) await new Promise<void>((resolve, reject) => {
        img.onload = () => resolve();
        img.onerror = reject;
      });
      if (!img.naturalWidth) throw new Error(t("打印页面加载失败。"));
    }));
    if (!iframe.isConnected) return;
    win.focus();
    win.print();
  } catch (error) {
    remove();
    throw error;
  }
}
