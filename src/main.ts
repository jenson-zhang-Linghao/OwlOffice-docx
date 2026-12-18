import { mountWordEditor } from "./app/createWordEditor";
import { DEMO_DOCUMENTS } from "./demoDocuments";
import { initialLocale, saveLocale, t } from "./ui/locale";
import "./styles/editor.css";
import "./styles/standalone.css";

const container = document.querySelector<HTMLElement>("#app");
if (!container) throw new Error("missing #app");

const url = new URL(location.href);
const locale = initialLocale(url, navigator.languages);
document.documentElement.lang = locale;
container.replaceChildren();
const editor = mountWordEditor(container, {
  locale,
  onLocaleChange: (next) => {
    saveLocale(next);
    const current = new URL(location.href);
    current.searchParams.set("lang", next);
    window.history.replaceState(window.history.state, "", current);
    document.documentElement.lang = next;
    document.title = t("OwlOffice Word · 开源在线 DOC/DOCX 编辑器");
  },
}, {
  startInView: url.searchParams.get("mode") === "view",
  aboutUrl: (language) => language === "en" ? "./en/about/" : "./about/",
});
document.title = t("OwlOffice Word · 开源在线 DOC/DOCX 编辑器");

const demo = DEMO_DOCUMENTS.find(({ id }) => id === url.searchParams.get("demo"));
if (demo) {
  const file = locale === "en" && "englishFile" in demo ? demo.englishFile : demo.file;
  void editor.openDocument(file, async () => {
    const response = await fetch(`${import.meta.env.BASE_URL}${file}`, { cache: "no-store" });
    if (!response.ok) throw new Error("读取示例文档失败");
    return response.arrayBuffer();
  }, true).catch((error: unknown) => editor.notifyOpenError(error, file));
}
