import { currentLocale, initialLocale, saveLocale, setLocale, t, type Locale } from "./ui/locale";
import { DocReader } from "./io/doc/DocReader";
import { DocxReader } from "./io/docx/reader/DocxReader";
import { Ribbon } from "./ui/ribbon/Ribbon";
import { StatusBar } from "./ui/statusbar/StatusBar";
import { Workspace } from "./ui/workspace/Workspace";
import { DEMO_DOCUMENTS } from "./demoDocuments";
import { documentStats } from "./edit/DocumentStats";
import type { Drawing } from "./model/inline/Drawing";
import "./styles/workspace.css";
import "./styles/navigation.css";
import "./styles/ribbon.css";
import "./styles/contextmenu.css";
import "./styles/statusbar.css";

const app = document.getElementById("app");
if (!app) {
  throw new Error("missing #app");
}

setLocale(initialLocale(new URL(location.href), navigator.languages));

app.className = "ho-word-app";
app.innerHTML = `
  <div id="ribbon"></div>
  <input id="file" type="file" accept=".doc,.docx" hidden />
  <input id="image" type="file" accept="image/png,image/jpeg,image/gif,image/webp,image/bmp,image/svg+xml" hidden />
  <input id="replace-image" type="file" accept="image/png,image/jpeg,image/gif,image/webp,image/bmp,image/svg+xml" hidden />
  <div id="open-feedback" class="ho-word-open-feedback" role="status" hidden></div>
  <div class="ho-word-open-progress" role="status" hidden>
    <strong>${t("正在打开文档…")}</strong>
    <span class="ho-word-open-name"></span>
    <progress aria-label="${t("正在打开文档")}"></progress>
  </div>
  <div id="workspace"></div>
  <footer id="statusbar" aria-label="${t("文档状态")}"></footer>
`;

const ribbonHost = app.querySelector<HTMLElement>("#ribbon");
const fileInput = app.querySelector<HTMLInputElement>("#file");
const imageInput = app.querySelector<HTMLInputElement>("#image");
const replaceImageInput = app.querySelector<HTMLInputElement>("#replace-image");
const openFeedback = app.querySelector<HTMLElement>("#open-feedback");
const openProgress = app.querySelector<HTMLElement>(".ho-word-open-progress")!;
const openProgressName = openProgress.querySelector<HTMLElement>(".ho-word-open-name")!;
const workspaceHost = app.querySelector<HTMLElement>("#workspace");
const statusHost = app.querySelector<HTMLElement>("#statusbar");
if (!ribbonHost || !fileInput || !imageInput || !replaceImageInput || !openFeedback || !workspaceHost || !statusHost) {
  throw new Error("app chrome missing");
}

const documentFontsReady = Promise.allSettled(document.fonts ? [
  document.fonts.load('400 12px "Carlito"'),
  document.fonts.load('700 12px "Carlito"'),
  document.fonts.load('italic 400 12px "Carlito"'),
  document.fonts.load('italic 700 12px "Carlito"'),
] : []);
const workspace = new Workspace(workspaceHost);
let replaceImageTarget: Drawing | undefined;
let statusBar = new StatusBar(statusHost, workspace);
let caption: string | undefined;
let renderOpenFeedback = () => "";
let openRequest = 0;

const ribbon = new Ribbon(ribbonHost, {
  changeLocale,
  references: workspace,
  view: workspace,
  applyFormat: (action) => workspace.applyFormat(action),
  applyCase: (mode) => workspace.applyCase(mode),
  applyEnclosed: (action) => workspace.applyEnclosed(action),
  inspectEnclosed: () => workspace.inspectEnclosed(),
  applyAsianLayout: (action) => workspace.applyAsianLayout(action),
  inspectAsianLayout: (kind) => workspace.inspectAsianLayout(kind),
  applySort: (options) => workspace.applySort(options),
  inspectSort: () => workspace.inspectSort(),
  toggleShowMarks: () => workspace.toggleShowMarks(),
  applyShading: (color) => workspace.applyShading(color),
  applyOutline: (action) => workspace.applyOutline(action),
  applyTableBorder: (mode) => workspace.applyTableBorder(mode),
  setBorderPen: (pen) => workspace.setBorderPen(pen),
  undo: () => {
    workspace.history.undo();
  },
  redo: () => {
    workspace.history.redo();
  },
  newBlank: () => {
    openRequest++;
    setOpenProgress();
    caption = undefined;
    showOpenFeedback();
    workspace.newBlank(currentLocale());
  },
  openFile: () => fileInput.click(),
  saveFile: () => {
    void downloadDocx();
  },
  insertTable: (rows, cols) => workspace.insertTable(rows, cols),
  insertCoverPage: (template) => workspace.insertCoverPage(template),
  removeCoverPage: () => workspace.removeCoverPage(),
  drawTextBox: (direction) => workspace.drawTextBox(direction),
  insertPageBreak: () => workspace.insertPageBreak(),
  insertBlankPage: () => workspace.insertBlankPage(),
  insertPicture: () => imageInput.click(),
  applyPictureWrap: (wrap) => workspace.applyPictureWrap(wrap),
  applyPicturePlace: (place) => workspace.applyPicturePlace(place),
  applyPictureSize: (width, height, lock) => workspace.applyPictureSize(width, height, lock),
  applyPictureAppearance: (action) => workspace.applyPictureAppearance(action),
  applyPicturePixels: (action) => workspace.applyPicturePixels(action),
  replacePicture: () => {
    replaceImageTarget = workspace.selectedPicture()?.drawing;
    if (replaceImageTarget) replaceImageInput.click();
  },
  applyTextBoxFormat: (change) => workspace.applyTextBoxFormat(change),
  applyLayerOrder: (action) => workspace.applyLayerOrder(action),
  applyAlign: (action, reference) => workspace.applyAlign(action, reference),
  applyDistribute: (axis) => workspace.applyDistribute(axis),
  applyRotate: (action) => workspace.applyRotate(action),
  toggleSelectionPane: () => workspace.toggleSelectionPane(),
  editHeader: () => workspace.editHeader(),
  editFooter: () => workspace.editFooter(),
  bandTools: {
    close: () => workspace.closeBand(),
    move: (direction) => workspace.moveBand(direction),
    toggleBody: () => workspace.toggleBandBody(),
    toggleLink: () => workspace.toggleBandLink(),
    distance: (slot, pixels) => workspace.setBandDistance(slot, pixels),
    date: () => workspace.insertBandDate(),
    field: (field) => workspace.insertBandField(field),
  },
  insertTableRow: () => workspace.insertTableRow(),
  deleteTableRow: () => workspace.deleteTableRow(),
  insertTableColumn: () => workspace.insertTableColumn(),
  deleteTableColumn: () => workspace.deleteTableColumn(),
  mergeTableCells: () => workspace.mergeTableCells(),
  splitTableCell: () => workspace.splitTableCell(),
  applyTableLayout: (action) => workspace.applyTableLayout(action),
  insertToc: () => workspace.insertToc(),
  insertPageNumber: () => workspace.insertPageNumber(),
  applyLink: (raw) => workspace.applyLink(raw),
  clearLink: () => workspace.clearLink(),
  beginComment: () => workspace.beginComment(),
  reviewState: () => workspace.reviewState(),
  reviewStats: () => {
    const document = workspace.bodyDocument();
    return document ? { ...documentStats(document), pages: workspace.pageCount } : undefined;
  },
  navigateComment: (direction) => workspace.navigateComment(direction),
  deleteComment: () => workspace.deleteComment(),
  toggleComments: () => workspace.toggleComments(),
  navigateRevision: (direction) => workspace.navigateRevision(direction),
  toggleTrackRevisions: () => workspace.toggleTrackRevisions(),
  addFootnote: (text) => workspace.addFootnote(text),
  showNote: (id) => workspace.showNote(id),
  acceptRevision: () => workspace.acceptRevision(),
  rejectRevision: () => workspace.rejectRevision(),
  toggleTitlePage: () => workspace.toggleTitlePage(),
  toggleEvenOdd: () => workspace.toggleEvenOdd(),
  setZoom: (zoom) => workspace.setZoom(zoom),
  print: () => workspace.print(),
  cut: () => {
    void workspace.cut();
  },
  copy: () => {
    void workspace.copy();
  },
  paste: () => {
    void workspace.paste();
  },
  startFormatPainter: (locked) => workspace.startFormatPainter(locked),
  cancelFormatPainter: () => {
    workspace.cancelFormatPainter();
  },
  findNext: (query) => workspace.findNext(query),
  findPrev: (query) => workspace.findPrev(query),
  replaceMatch: (query, replacement) => workspace.replaceMatch(query, replacement),
  replaceAllMatches: (query, replacement) => workspace.replaceAllMatches(query, replacement),
  closeFind: () => workspace.closeFind(),
  formatState: () => workspace.formatState(documentCaption()),
});
workspace.onUi((revealTableLayout) => ribbon.sync(revealTableLayout));
workspace.onFindRequest((replace) => ribbon.openFind(replace));
workspace.onSave(() => {
  void downloadDocx();
});
syncAppLanguage();
workspace.newBlank(currentLocale());

const demoName = new URLSearchParams(location.search).get("demo");
const demo = DEMO_DOCUMENTS.find(({ id }) => id === demoName);
if (demo) {
  void openDemo(currentLocale() === "en" && "englishFile" in demo ? demo.englishFile : demo.file);
}

async function downloadDocx(): Promise<void> {
  const data = await workspace.exportDocx();
  const blob = new Blob([data], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
  const caption = documentCaption();
  const name = caption.toLowerCase().endsWith(".docx") ? caption : `${caption.replace(/\.doc$/i, "")}.docx`;
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  link.click();
  URL.revokeObjectURL(url);
}

window.addEventListener("resize", () => {
  workspace.resizeViewport();
});

window.addEventListener("keydown", (event) => {
  if (!(event.metaKey || event.ctrlKey) || event.altKey) {
    return;
  }
  const key = event.key.toLowerCase();
  if (key === "s") {
    event.preventDefault();
    void downloadDocx();
  } else if (key === "f") {
    event.preventDefault();
    ribbon.openFind();
  } else if (key === "h") {
    event.preventDefault();
    ribbon.openFind(true);
  } else if (key === "p") {
    event.preventDefault();
    workspace.print();
  } else if (event.key === "0") {
    event.preventDefault();
    workspace.setZoom(1);
  }
});

fileInput.addEventListener("change", async () => {
  const file = fileInput.files?.[0];
  if (!file) {
    return;
  }
  fileInput.value = "";
  await openNamedDocument(file.name, () => file.arrayBuffer());
});

imageInput.addEventListener("change", async () => {
  const file = imageInput.files?.[0];
  if (!file) {
    return;
  }
  try {
    await workspace.insertPictureFile(file);
  } finally {
    imageInput.value = "";
  }
});

replaceImageInput.addEventListener("change", async () => {
  const file = replaceImageInput.files?.[0];
  const target = replaceImageTarget;
  replaceImageTarget = undefined;
  replaceImageInput.value = "";
  if (file && !await workspace.replacePictureFile(file, target)) {
    ribbon.showPictureFeedback(t("无法更改图片，请确认原图片仍处于选中状态。"));
  }
});

async function openDemo(name: string): Promise<void> {
  await openNamedDocument(name, async () => {
    const response = await fetch(`${import.meta.env.BASE_URL}${name}`, { cache: "no-store" });
    if (!response.ok) throw new Error("读取示例文档失败");
    return response.arrayBuffer();
  });
}

async function openNamedDocument(name: string, read: () => Promise<ArrayBuffer>): Promise<void> {
  const request = ++openRequest;
  showOpenFeedback();
  setOpenProgress(name);
  try {
    const [data] = await Promise.all([read(), paintOpenProgress(), documentFontsReady]);
    if (request !== openRequest) return;
    const legacy = DocReader.matches(data) ? await new DocReader().read(data) : undefined;
    const document = legacy?.document ?? await new DocxReader().read(data);
    if (request !== openRequest) return;
    document.fileName = name;
    workspace.load(document, currentLocale());
    caption = name;
    const warnings = legacy?.warnings;
    if (warnings?.length) {
      showOpenFeedback(() => t("已导入旧版 Word 文档。{warnings}可能不完整。", {
        warnings: currentLocale() === "en" ? new Intl.ListFormat("en").format(warnings.map((warning) => t(warning))) : warnings.join("、"),
      }));
    }
    ribbon.sync();
  } catch (error) {
    if (request === openRequest) {
      showOpenFeedback(() => t("无法打开 {name}。{detail}", {
        name, detail: t(error instanceof Error ? error.message : "读取文档失败"),
      }));
    }
  } finally {
    if (request === openRequest) setOpenProgress();
  }
}

function setOpenProgress(name?: string): void {
  openProgressName.textContent = name ?? "";
  openProgress.hidden = name === undefined;
  if (openProgress.hidden) {
    workspaceHost?.removeAttribute("aria-busy");
  } else {
    workspaceHost?.setAttribute("aria-busy", "true");
  }
}

function paintOpenProgress(): Promise<void> {
  if (document.hidden) return Promise.resolve();
  // The first animation callback runs before paint. Yield one rendered frame
  // before XML parsing or layout can occupy the main thread.
  return new Promise((resolve) => {
    const timeout = window.setTimeout(finish, 100);
    let frame = window.requestAnimationFrame(() => {
      frame = window.requestAnimationFrame(finish);
    });
    // A tab that becomes hidden may stop receiving animation frames.
    function finish(): void {
      window.clearTimeout(timeout);
      window.cancelAnimationFrame(frame);
      resolve();
    }
  });
}

function documentCaption(): string {
  return caption ?? t("未命名文档");
}

function changeLocale(locale: Locale): void {
  if (locale === currentLocale()) return;
  setLocale(locale);
  saveLocale(locale);
  const url = new URL(location.href);
  url.searchParams.set("lang", locale);
  window.history.replaceState(window.history.state, "", url);
  syncAppLanguage();
  ribbon.refreshLocale();
  if (statusHost) {
    statusBar.dispose();
    statusBar = new StatusBar(statusHost, workspace);
  }
  workspace.refreshLocale();
}

function syncAppLanguage(): void {
  document.documentElement.lang = currentLocale();
  document.title = t("hump Word · 开源在线 DOC/DOCX 编辑器");
  openProgress.querySelector("strong")!.textContent = t("正在打开文档…");
  openProgress.querySelector("progress")!.setAttribute("aria-label", t("正在打开文档"));
  statusHost?.setAttribute("aria-label", t("文档状态"));
  showOpenFeedback(renderOpenFeedback);
}

function showOpenFeedback(render = () => ""): void {
  renderOpenFeedback = render;
  if (!openFeedback) return;
  const message = render();
  openFeedback.textContent = message;
  openFeedback.hidden = !message;
}
