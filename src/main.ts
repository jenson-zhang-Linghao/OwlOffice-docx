import { DocReader } from "./io/doc/DocReader";
import { DocxReader } from "./io/docx/reader/DocxReader";
import { Ribbon } from "./ui/ribbon/Ribbon";
import { StatusBar } from "./ui/statusbar/StatusBar";
import { Workspace } from "./ui/workspace/Workspace";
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

app.className = "ho-word-app";
app.innerHTML = `
  <div id="ribbon"></div>
  <input id="file" type="file" accept=".doc,.docx" hidden />
  <input id="image" type="file" accept="image/png,image/jpeg,image/gif,image/webp,image/bmp,image/svg+xml" hidden />
  <input id="replace-image" type="file" accept="image/png,image/jpeg,image/gif,image/webp,image/bmp,image/svg+xml" hidden />
  <div id="open-feedback" class="ho-word-open-feedback" role="status" hidden></div>
  <div id="workspace"></div>
  <footer id="statusbar" aria-label="文档状态"></footer>
`;

const ribbonHost = app.querySelector<HTMLElement>("#ribbon");
const fileInput = app.querySelector<HTMLInputElement>("#file");
const imageInput = app.querySelector<HTMLInputElement>("#image");
const replaceImageInput = app.querySelector<HTMLInputElement>("#replace-image");
const openFeedback = app.querySelector<HTMLElement>("#open-feedback");
const workspaceHost = app.querySelector<HTMLElement>("#workspace");
const statusHost = app.querySelector<HTMLElement>("#statusbar");
if (!ribbonHost || !fileInput || !imageInput || !replaceImageInput || !openFeedback || !workspaceHost || !statusHost) {
  throw new Error("app chrome missing");
}

const workspace = new Workspace(workspaceHost);
let replaceImageTarget: Drawing | undefined;
new StatusBar(statusHost, workspace);
let caption = "未命名文档";
let openRequest = 0;

const ribbon = new Ribbon(ribbonHost, {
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
    caption = "未命名文档";
    showOpenFeedback("");
    workspace.newBlank();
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
  formatState: () => workspace.formatState(caption),
});
workspace.onUi((revealTableLayout) => ribbon.sync(revealTableLayout));
workspace.onFindRequest((replace) => ribbon.openFind(replace));
workspace.onSave(() => {
  void downloadDocx();
});
workspace.newBlank();

const demoName = new URLSearchParams(location.search).get("demo");
if (demoName === "toc") {
  void openDemo("toc-demo.docx");
} else if (demoName === "header") {
  void openDemo("header-demo.docx");
} else if (demoName === "wrap") {
  void openDemo("wrap-demo.docx");
} else if (demoName === "paragraph") {
  void openDemo("paragraph-demo.docx");
} else if (demoName === "mix") {
  void openDemo("mix-demo.docx");
} else if (demoName === "table") {
  void openDemo("table-demo.docx");
} else if (demoName === "span") {
  void openDemo("table-span-demo.docx");
} else if (demoName === "link") {
  void openDemo("link-demo.docx");
} else if (demoName === "review") {
  void openDemo("review-demo.docx");
} else if (demoName === "review-track") {
  void openDemo("review-track-demo.docx");
} else if (demoName === "review-notes") {
  void openDemo("review-notes-demo.docx");
} else if (demoName === "graphic") {
  void openDemo("graphic-demo.docx");
} else if (demoName === "shape") {
  void openDemo("shape-demo.docx");
} else if (demoName === "math") {
  void openDemo("math-demo.docx");
} else if (demoName === "find") {
  void openDemo("find-demo.docx");
} else if (demoName === "pages") {
  void openDemo("pages-demo.docx");
}

async function downloadDocx(): Promise<void> {
  const data = await workspace.exportDocx();
  const blob = new Blob([data], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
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
  const request = ++openRequest;
  try {
    await openNamedDocument(await file.arrayBuffer(), file.name, request);
  } catch (error) {
    if (request === openRequest) {
      showOpenFeedback(`无法打开 ${file.name}。${error instanceof Error ? error.message : "读取文档失败"}`);
    }
  }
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
    ribbon.showPictureFeedback("无法更改图片，请确认原图片仍处于选中状态。");
  }
});

async function openDemo(name: string): Promise<void> {
  const request = ++openRequest;
  const response = await fetch(`${import.meta.env.BASE_URL}${name}`, { cache: "no-store" });
  if (!response.ok) throw new Error(`Unable to load demo document: ${name}`);
  await openNamedDocument(await response.arrayBuffer(), name, request);
}

async function openNamedDocument(data: ArrayBuffer, name: string, request: number): Promise<void> {
  const legacy = DocReader.matches(data) ? await new DocReader().read(data) : undefined;
  const document = legacy?.document ?? await new DocxReader().read(data);
  if (request !== openRequest) return;
  document.fileName = name;
  workspace.load(document);
  caption = name;
  const warnings = legacy?.warnings;
  showOpenFeedback(warnings?.length ? `已导入旧版 Word 文档。${warnings.join("、")}可能不完整。` : "");
  ribbon.sync();
}

function showOpenFeedback(message: string): void {
  if (!openFeedback) return;
  openFeedback.textContent = message;
  openFeedback.hidden = !message;
}
