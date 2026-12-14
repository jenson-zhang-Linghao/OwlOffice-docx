import { PICTURE_ACCEPT } from "../io/ImageFormat";
import { currentLocale, setLocale, t, type Locale } from "../ui/locale.js";
import { DocReader } from "../io/doc/DocReader";
import { DocxReader } from "../io/docx/reader/DocxReader";
import { Ribbon } from "../ui/ribbon/Ribbon";
import type { WordTopBarOptions } from "../ui/ribbon/TopBarOptions.js";
import { StatusBar } from "../ui/statusbar/StatusBar";
import { Workspace } from "../ui/workspace/Workspace";
import { documentStats } from "../edit/DocumentStats";
import type { Drawing } from "../model/inline/Drawing";

export type WordLocale = Locale;

export interface WordEditorOptions {
  locale?: WordLocale;
  topBar?: WordTopBarOptions;
  onChange?: () => void;
  onSave?: (file: File) => void | Promise<void>;
  onLocaleChange?: (locale: WordLocale) => void;
  onImportWarnings?: (warnings: readonly string[]) => void;
  onError?: (error: unknown) => void;
}

export interface WordEditor {
  open(file: File): Promise<void>;
  newDocument(): void;
  exportFile(): Promise<File>;
  setLocale(locale: WordLocale): void;
  setTopBar(options: WordTopBarOptions): void;
  destroy(): void;
}

interface SiteOptions {
  aboutUrl: (locale: WordLocale) => string;
}

const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
let mounted = false;

export function createWordEditor(container: HTMLElement, options?: WordEditorOptions): WordEditor {
  return mountWordEditor(container, options);
}

export function mountWordEditor(container: HTMLElement, options: WordEditorOptions = {}, site?: SiteOptions) {
  if (!container.isConnected || container.ownerDocument !== document) {
    throw new Error("Mount OwlOffice Word in a connected element in the current document.");
  }
  if (mounted || document.querySelector("[data-hump-word-editor]")) {
    throw new Error("A OwlOffice Word editor is already mounted. Destroy it before mounting another.");
  }
  const lifecycle = new AbortController();
  const { signal } = lifecycle;
  setLocale(options.locale ?? "zh-CN");
  const app = document.createElement("div");
  app.className = site ? "ho-word-app" : "ho-word-app is-embedded";
  app.dataset.humpWordEditor = "";
  app.lang = currentLocale();
  app.innerHTML = `
    <div data-word-slot="ribbon"></div>
    <input data-word-slot="file" type="file" accept=".doc,.docx" hidden />
    <input data-word-slot="image" type="file" accept="${PICTURE_ACCEPT}" hidden />
    <input data-word-slot="replace-image" type="file" accept="${PICTURE_ACCEPT}" hidden />
    <div data-word-slot="open-feedback" class="ho-word-open-feedback" role="status" hidden></div>
    <div class="ho-word-open-progress" role="status" hidden>
      <strong>${t("正在打开文档…")}</strong>
      <span class="ho-word-open-name"></span>
      <progress aria-label="${t("正在打开文档")}"></progress>
    </div>
    <div data-word-slot="workspace"></div>
    <footer data-word-slot="statusbar" aria-label="${t("文档状态")}"></footer>
  `;

  container.append(app);
  const ribbonHost = app.querySelector<HTMLElement>('[data-word-slot="ribbon"]')!;
  const fileInput = app.querySelector<HTMLInputElement>('[data-word-slot="file"]')!;
  const imageInput = app.querySelector<HTMLInputElement>('[data-word-slot="image"]')!;
  const replaceImageInput = app.querySelector<HTMLInputElement>('[data-word-slot="replace-image"]')!;
  const openFeedback = app.querySelector<HTMLElement>('[data-word-slot="open-feedback"]')!;
  const openProgress = app.querySelector<HTMLElement>(".ho-word-open-progress")!;
  const openProgressName = openProgress.querySelector<HTMLElement>(".ho-word-open-name")!;
  const workspaceHost = app.querySelector<HTMLElement>('[data-word-slot="workspace"]')!;
  const statusHost = app.querySelector<HTMLElement>('[data-word-slot="statusbar"]')!;
  const overlays = document.createElement("div");
  overlays.className = "ho-word-overlays";
  app.append(overlays);
  const documentFontsReady = Promise.allSettled(document.fonts ? [
    document.fonts.load('400 12px "Carlito"'),
    document.fonts.load('700 12px "Carlito"'),
    document.fonts.load('italic 400 12px "Carlito"'),
    document.fonts.load('italic 700 12px "Carlito"'),
  ] : []);
  const workspace = new Workspace(workspaceHost);
  const resize = () => {
    if (!signal.aborted) workspace.resizeViewport();
  };
  const observer = typeof ResizeObserver === "function" ? new ResizeObserver(resize) : undefined;
  observer?.observe(app);
  window.addEventListener("resize", resize, { signal });
  let replaceImageTarget: Drawing | undefined;
  let statusBar = new StatusBar(statusHost, workspace, site?.aboutUrl(currentLocale()) ?? null);
  let caption: string | undefined;
  let renderOpenFeedback = () => "";
  let openRequest = 0;
  let saving = false;
  let changeQueued = false;

  const ribbon = new Ribbon(ribbonHost, {
    changeLocale,
    showDemos: !!site,
    topBar: options.topBar,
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
    newBlank: () => newDocument(true),
    openFile: () => fileInput.click(),
    saveFile: () => { void saveFile(); },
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
  }, overlays);
  const unsubscribeUi = workspace.onUi((revealTableLayout) => ribbon.sync(revealTableLayout));
  workspace.onPictureReadError = (error) => {
    if (signal.aborted) return;
    ribbon.showPictureFeedback(t("无法读取图片，请检查文件是否损坏或格式是否受支持。"));
    options.onError?.(error);
  };
  workspace.onFindRequest((replace) => ribbon.openFind(replace));
  const unsubscribeSave = workspace.onSave(() => { void saveFile(); });
  syncLanguage();
  workspace.newBlank(currentLocale(), !!site);
  const unsubscribeChange = workspace.onStatusChange((change) => {
    if (change !== "content" || !options.onChange || changeQueued) return;
    changeQueued = true;
    queueMicrotask(() => {
      changeQueued = false;
      if (!signal.aborted) options.onChange?.();
    });
  });
  mounted = true;

  function assertMounted(): void {
    if (signal.aborted) throw new DOMException("The OwlOffice Word editor has been destroyed.", "AbortError");
  }

  function newDocument(focus = false): void {
    assertMounted();
    openRequest++;
    setOpenProgress();
    caption = undefined;
    showOpenFeedback();
    workspace.newBlank(currentLocale(), focus);
  }

  async function exportFile(): Promise<File> {
    assertMounted();
    const name = documentCaption().replace(/\.docx?$/i, "") + ".docx";
    const data = await workspace.exportDocx();
    assertMounted();
    return new File([data], name, { type: DOCX_MIME });
  }

  async function saveFile(): Promise<void> {
    if (saving || signal.aborted) return;
    saving = true;
    const request = openRequest;
    try {
      const file = await exportFile();
      if (request !== openRequest) return;
      if (options.onSave) await options.onSave(file);
      else download(file);
    } catch (error) {
      if (!signal.aborted && request === openRequest) reportError(error, () => t("无法保存文档。{detail}", {
        detail: errorDetail(error),
      }));
    } finally {
      saving = false;
    }
  }

  const shortcutTarget = site ? window : app;
  shortcutTarget.addEventListener("keydown", (event) => {
    if (!(event instanceof KeyboardEvent) || event.defaultPrevented || event.isComposing ||
        !(event.metaKey || event.ctrlKey) || event.altKey) return;
    const key = event.key.toLowerCase();
    if (!["s", "f", "h", "p", "0"].includes(key)) return;
    event.preventDefault();
    if (key === "s") void saveFile();
    else if (key === "f") ribbon.openFind();
    else if (key === "h") ribbon.openFind(true);
    else if (key === "p") void workspace.print();
    else workspace.setZoom(1);
  }, { signal });

  fileInput.addEventListener("change", () => {
    const file = fileInput.files?.[0];
    if (!file) return;
    fileInput.value = "";
    void openDocument(file.name, () => file.arrayBuffer(), true).catch((error: unknown) => {
      notifyOpenError(error, file.name);
    });
  }, { signal });

  imageInput.addEventListener("change", async () => {
    const file = imageInput.files?.[0];
    imageInput.value = "";
    if (file) await workspace.insertPictureFile(file);
  }, { signal });

  replaceImageInput.addEventListener("change", async () => {
    const file = replaceImageInput.files?.[0];
    const target = replaceImageTarget;
    replaceImageTarget = undefined;
    replaceImageInput.value = "";
    if (file && !await workspace.replacePictureFile(file, target) && !signal.aborted) {
      ribbon.showPictureFeedback(t("无法更改图片，请检查文件格式并确认原图片仍处于选中状态。"));
    }
  }, { signal });

  async function openDocument(name: string, read: () => Promise<ArrayBuffer>, focus = false): Promise<void> {
    assertMounted();
    const request = ++openRequest;
    const checkRequest = () => {
      assertMounted();
      if (request !== openRequest) throw new DOMException("A newer document request superseded this one.", "AbortError");
    };
    showOpenFeedback();
    setOpenProgress(name);
    try {
      const [data] = await Promise.all([read(), paintOpenProgress(), documentFontsReady]);
      checkRequest();
      const legacy = DocReader.matches(data) ? await new DocReader().read(data) : undefined;
      const parsed = legacy?.document ?? await new DocxReader().read(data);
      checkRequest();
      parsed.fileName = name;
      workspace.load(parsed, currentLocale(), focus);
      caption = name;
      ribbon.sync();
      const warnings = legacy?.warnings;
      if (warnings?.length) {
        showOpenFeedback(() => t("已导入旧版 Word 文档。{warnings}可能不完整。", {
          warnings: currentLocale() === "en" ? new Intl.ListFormat("en").format(warnings.map((warning) => t(warning))) : warnings.join("、"),
        }));
        options.onImportWarnings?.(warnings);
      }
    } catch (error) {
      checkRequest();
      throw error;
    } finally {
      if (request === openRequest && !signal.aborted) setOpenProgress();
    }
  }

  function notifyOpenError(error: unknown, name: string): void {
    if (signal.aborted || error instanceof DOMException && error.name === "AbortError") return;
    reportError(error, () => t("无法打开 {name}。{detail}", { name, detail: errorDetail(error) }));
  }

  function reportError(error: unknown, message: () => string): void {
    showOpenFeedback(message);
    options.onError?.(error);
  }

  function setOpenProgress(name?: string): void {
    openProgressName.textContent = name ?? "";
    openProgress.hidden = name === undefined;
    if (openProgress.hidden) workspaceHost.removeAttribute("aria-busy");
    else workspaceHost.setAttribute("aria-busy", "true");
  }

  function documentCaption(): string {
    return caption ?? t("未命名文档");
  }

  function changeLocale(locale: WordLocale): void {
    assertMounted();
    if (locale === currentLocale()) return;
    setLocale(locale);
    syncLanguage();
    ribbon.refreshLocale();
    statusBar.dispose();
    statusBar = new StatusBar(statusHost, workspace, site?.aboutUrl(locale) ?? null);
    workspace.refreshLocale();
    options.onLocaleChange?.(locale);
  }

  function syncLanguage(): void {
    app.lang = currentLocale();
    openProgress.querySelector("strong")!.textContent = t("正在打开文档…");
    openProgress.querySelector("progress")!.setAttribute("aria-label", t("正在打开文档"));
    statusHost.setAttribute("aria-label", t("文档状态"));
    showOpenFeedback(renderOpenFeedback);
  }

  function showOpenFeedback(render = () => ""): void {
    renderOpenFeedback = render;
    const message = render();
    openFeedback.textContent = message;
    openFeedback.hidden = !message;
  }

  return {
    open: (file: File) => openDocument(file.name, () => file.arrayBuffer()),
    openDocument,
    notifyOpenError,
    newDocument: () => newDocument(),
    exportFile,
    setLocale: changeLocale,
    setTopBar: (visibility: WordTopBarOptions) => {
      assertMounted();
      ribbon.setTopBar(visibility);
    },
    destroy: () => {
      if (signal.aborted) return;
      lifecycle.abort();
      observer?.disconnect();
      unsubscribeChange();
      unsubscribeSave();
      unsubscribeUi();
      statusBar.dispose();
      ribbon.destroy();
      workspace.dispose();
      app.remove();
      mounted = false;
    },
  };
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

function errorDetail(error: unknown): string {
  return t(error instanceof Error ? error.message : "读取文档失败");
}

function download(file: File): void {
  const url = URL.createObjectURL(file);
  const link = document.createElement("a");
  link.href = url;
  link.download = file.name;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}
