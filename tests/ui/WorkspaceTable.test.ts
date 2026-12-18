import { CompoundFile } from "../../src/io/doc/CompoundFile";
import { writeCompound } from "../../src/io/doc/writer/CompoundWriter";
import { DocWriter } from "../../src/io/doc/DocWriter";
import { legacyDocFixture } from "../fixtures/legacy-doc";
import { DocReader } from "../../src/io/doc/DocReader";
import { describe, expect, it, vi } from "vitest";
import { createWordEditor } from "../../src/library";
import { Block } from "../../src/model/block/Block";
import { InsertCommand } from "../../src/edit/InsertCommand";
import { documentStats } from "../../src/edit/DocumentStats";
import { DocxWriter } from "../../src/io/docx/writer/DocxWriter";
import { DocxReader } from "../../src/io/docx/reader/DocxReader";
import { DocxPackage } from "../../src/io/docx/ooxml/DocxPackage";
import { Paragraph } from "../../src/model/block/Paragraph";
import { Document } from "../../src/model/document/Document";
import { syncToc } from "../../src/model/toc/Toc";
import { WordStreamBuilder } from "../../src/model/flatten/WordStreamBuilder";
import { StoryPainter } from "../../src/render/story/StoryPainter";
import { PagePainter } from "../../src/render/page/PagePainter";
import { CaretPos } from "../../src/selection/CaretPos";
import { cmToPx, pxToTwip } from "../../src/shared/units";
import { currentLocale, setLocale } from "../../src/ui/locale";
import { Ribbon, type RibbonHost } from "../../src/ui/ribbon/Ribbon";
import { StatusBar } from "../../src/ui/statusbar/StatusBar";
import { Workspace } from "../../src/ui/workspace/Workspace";

function stubCanvas2d() {
  const ctx = {
    canvas: { width: 800, height: 600 },
    save() {},
    restore() {},
    scale() {},
    translate() {},
    rotate() {},
    setTransform() {},
    getTransform() { return new DOMMatrix(); },
    clearRect() {},
    fillRect() {},
    strokeRect() {},
    beginPath() {},
    moveTo() {},
    lineTo() {},
    stroke() {},
    fill() {},
    ellipse() {},
    rect() {},
    clip() {},
    setLineDash() {},
    fillText() {},
    measureText: (text: string) => ({ width: text.length * 8 }),
    drawImage() {},
    font: "",
    fillStyle: "",
    strokeStyle: "",
    lineWidth: 1,
    textBaseline: "alphabetic",
  } as unknown as CanvasRenderingContext2D;
  return vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockImplementation(() => ctx);
}

function emptyDoc(): Document {
  const document = new Document();
  const paragraph = new Paragraph(1);
  paragraph.addBlock(new Block());
  document.addParagraph(paragraph);
  new WordStreamBuilder().buildStoryOnly(document);
  return document;
}

describe("Word editor embedding", () => {
  it("自定义双栏预览、无效宽度和导出精度", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const editor = createWordEditor(container);
    const click = (selector: string) => container.querySelector<HTMLButtonElement>(selector)!.click();
    const dialog = container.querySelector<HTMLDialogElement>(".ho-word-layout-dialog")!;
    const field = (name: string) => dialog.querySelector<HTMLInputElement>(`[name="${name}"]`)!;
    const change = (name: string, value: string) => {
      field(name).value = value;
      field(name).dispatchEvent(new Event("input", { bubbles: true }));
    };
    try {
      click("[data-tab=layout]");
      click("[data-layout-field=columns]");
      change("columns", "left");
      expect(+field("leftColumn").value).toBeLessThan(+field("rightColumn").value);
      change("columns", "right");
      expect(+field("leftColumn").value).toBeGreaterThan(+field("rightColumn").value);
      change("columns", "custom");
      change("gap", "0.8");
      change("leftColumn", "18");
      click(".ho-word-layout-dialog button[type=submit]");
      expect(dialog.open).toBe(true);
      change("leftColumn", "5");
      expect(field("rightColumn").value).toBe("10.12");
      click(".ho-word-layout-dialog button[type=submit]");
      const copy = await new DocxReader().read(await (await editor.exportFile()).arrayBuffer());
      expect(copy.sections[0].columns?.items[0]).toEqual({ widthPx: 189, spacingPx: 454 / 15 });
      click("[data-act=undo]");
      click("[data-layout-field=columns]");
      expect(field("columns").value).toBe("1");
    } finally {
      editor.destroy();
      container.remove();
      canvas.mockRestore();
    }
  });

  it("页面设置支持预览、取消、实际换页尺寸和一次撤销", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const editor = createWordEditor(container);
    const click = (selector: string) => container.querySelector<HTMLButtonElement>(selector)!.click();
    const dialog = container.querySelector<HTMLDialogElement>(".ho-word-layout-dialog")!;
    const field = (name: string) => dialog.querySelector<HTMLInputElement>(`[name="${name}"]`)!;
    const change = (name: string, value: string) => {
      field(name).value = value;
      field(name).dispatchEvent(new Event("input", { bubbles: true }));
    };
    try {
      click("[data-tab=layout]");
      click("[data-layout-field=paper]");
      change("paper", "A3");
      expect(dialog.querySelector("output")?.textContent).toContain("29.7 × 42");
      click(".ho-word-layout-dialog button[type=button]");
      click("[data-layout-field=orientation]");
      expect(field("paper").value).toBe("A4");
      change("orientation", "landscape");
      change("topMarginPx", "30");
      click(".ho-word-layout-dialog button[type=submit]");
      expect(dialog.open).toBe(true);
      change("topMarginPx", "2");
      change("columns", "3");
      change("grid", "linesAndChars");
      change("pitch", "20");
      change("charSpace", "1.5");
      change("gap", "25");
      click(".ho-word-layout-dialog button[type=submit]");
      expect(dialog.open).toBe(true);
      change("gap", "0.8");
      expect(dialog.querySelectorAll(".ho-word-layout-sheet span")).toHaveLength(3);
      click(".ho-word-layout-dialog button[type=submit]");
      expect(dialog.open).toBe(false);
      expect(container.querySelector<HTMLButtonElement>("[data-act=undo]")?.disabled).toBe(false);
      click("[data-act=undo]");
      expect(container.querySelector(".ho-word-layout-summary")?.textContent).toContain("21 × 29.7");
      click("[data-act=redo]");
      const copy = await new DocxReader().read(await (await editor.exportFile()).arrayBuffer());
      expect(copy.sections[0].docGridType).toBe("linesAndChars");
      expect(copy.sections[0].linePitchPx).toBeCloseTo(20 * 4 / 3);
      expect(copy.sections[0].gridCharSpace).toBe(6144);
      expect(copy.sections[0].columns?.count).toBe(3);
      expect(copy.sections[0].columns?.spacingPx).toBeCloseTo(cmToPx(.8), 1);
      expect(copy.sections[0].orientation).toBe("landscape");
      expect(copy.sections[0].topMarginPx).toBeCloseTo(cmToPx(2), 1);
    } finally {
      editor.destroy();
      container.remove();
      canvas.mockRestore();
    }
  });

  it.each(["accept", "reject"])("DOC 保存后重新打开，在审阅工具栏处理修订并再次保存 (%s)", async (action) => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const previousLocale = currentLocale();
    const editor = createWordEditor(container);
    const model = emptyDoc();
    const p = model.paragraphs.head!.data;
    p.blocks[0].text = "正文";
    p.addBlock(Object.assign(new Block(), { text: "旧", revision: { kind: "del", id: "1", author: "甲" } }));
    const click = (selector: string) => container.querySelector<HTMLButtonElement>(selector)!.click();
    try {
      await editor.open(new File([new DocWriter().write(model)], "审阅.doc"));
      click("[data-tab=review]");
      click("[data-act=track-revisions]");
      const input = container.querySelector<HTMLTextAreaElement>(".ho-word-ime")!;
      input.value = "新";
      input.dispatchEvent(new Event("input"));
      const saved = await editor.exportFile();
      expect(saved.name).toBe("审阅.doc");
      const imported = (await new DocReader().read(await saved.arrayBuffer())).document;
      expect(imported.trackRevisions).toBe(true);
      expect(imported.paragraphs.head!.data.blocks.filter(b => b.revision).map(b => b.revision!.kind).sort()).toEqual(["del", "ins"]);
      await editor.open(saved);
      click("[data-tab=review]");
      expect(container.querySelector("[data-act=track-revisions]")?.getAttribute("aria-pressed")).toBe("true");
      click("[data-act=track-revisions]");
      for (let i = 0; i < 2; i++) {
        click("[data-act=next-revision]");
        click("[data-act=" + action + "-revision]");
      }
      const output = (await new DocReader().read(await (await editor.exportFile()).arrayBuffer())).document;
      expect(output.trackRevisions).toBe(false);
      expect(output.paragraphText()).toEqual([action === "accept" ? "新正文" : "正文旧"]);
      expect(output.paragraphs.head!.data.blocks.some(b => b.revision)).toBe(false);
    } finally {
      editor.destroy();
      setLocale(previousLocale);
      container.remove();
      canvas.mockRestore();
    }
  });

  it("在 DOC 中定位和删除批注，撤销后保存仍保留选中范围", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const previousLocale = currentLocale();
    const editor = createWordEditor(container);
    const model = emptyDoc();
    const p = model.paragraphs.head!.data;
    p.blocks[0].text = "检查范围";
    p.blocks[0].commentIds = ["3"];
    p.addBlock(Object.assign(new Block(), { text: "1", commentRef: "3" }));
    model.comments = [{ id: "3", author: "同事", text: "核对内容" }];
    const click = (selector: string) => container.querySelector<HTMLButtonElement>(selector)!.click();
    const read = async () => (await new DocReader().read(await (await editor.exportFile()).arrayBuffer())).document;
    try {
      await editor.open(new File([new DocWriter().write(model)], "批注.doc"));
      click("[data-tab=review]");
      click("[data-act=next-comment]");
      expect(container.querySelector("[data-margin-comment][aria-current]")?.textContent).toContain("核对内容");
      click("[data-act=delete-comment]");
      const removed = await read();
      expect(removed.comments).toEqual([]);
      expect(removed.paragraphText()).toEqual(["检查范围"]);
      click("[data-act=undo]");
      const restored = await read();
      expect(restored.comments[0]).toMatchObject({ author: "同事", text: "核对内容" });
      expect(restored.paragraphs.head!.data.blocks[0].commentIds).toEqual([restored.comments[0].id]);
    } finally {
      editor.destroy();
      setLocale(previousLocale);
      container.remove();
      canvas.mockRestore();
    }
  });

  it("按实际输入格式保存，未编辑 DOC 保留原件，另存副本不改变默认格式", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const previousLocale = currentLocale();
    const saved: File[] = [];
    const editor = createWordEditor(container, { onSave: file => { saved.push(file); } });
    const get = (selector: string) => container.querySelector<HTMLElement>(selector)!;
    try {
      const original = legacyDocFixture();
      await editor.open(new File([original], "江西.docx"));
      const first = await editor.exportFile();
      expect(first.name).toBe("江西.doc");
      expect(first.type).toBe("application/msword");
      expect(new Uint8Array(await first.arrayBuffer())).toEqual(new Uint8Array(original));
      const ime = get(".ho-word-ime") as HTMLTextAreaElement;
      ime.value = "修改";
      ime.dispatchEvent(new Event("input"));
      ime.dispatchEvent(new KeyboardEvent("keydown", { key: "s", ctrlKey: true, bubbles: true, cancelable: true }));
      await vi.waitFor(() => expect(saved).toHaveLength(1));
      const edited = await new DocReader().read(await saved[0].arrayBuffer());
      expect(edited.document.paragraphText().join("")).toContain("修改");
      get(".ho-word-save-as [data-drop-toggle]").click();
      expect(get(".ho-word-save-as").classList.contains("is-open")).toBe(true);
      get("[data-act=save-docx]").click();
      await vi.waitFor(() => expect(saved).toHaveLength(2));
      expect(saved[1].name).toBe("江西.docx");
      expect((await new DocxReader().read(await saved[1].arrayBuffer())).paragraphText().join("")).toContain("修改");
      expect((await editor.exportFile()).name).toBe("江西.doc");
      editor.setTopBar({ saveAs: false });
      expect(get(".ho-word-save-as").hidden).toBe(true);
      expect(get("[data-act=save]").hidden).toBe(false);
      editor.newDocument();
      expect((await editor.exportFile()).name).toBe("未命名文档.docx");
      expect((await editor.exportFile("doc")).type).toBe("application/msword");
    } finally {
      editor.destroy();
      setLocale(previousLocale);
      container.remove();
      canvas.mockRestore();
    }
  });

  it.each(["Macros", "ObjectPool"] as const)("撤销全部修改后恢复包含 %s 的原始 DOC，重做后重新检查风险", async storage => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const previousLocale = currentLocale();
    const onExportWarnings = vi.fn();
    const editor = createWordEditor(container, { locale: "zh-CN", onExportWarnings });
    const original = legacyDocFixture(storage);
    const risk = storage === "Macros" ? "宏" : "嵌入对象";
    const read = async () => (await editor.exportFile()).arrayBuffer();
    const key = (key: string) => ime.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: true, bubbles: true }));
    const ime = container.querySelector<HTMLTextAreaElement>(".ho-word-ime")!;
    try {
      await editor.open(new File([original], "副本.doc"));
      expect(editor.getDocSaveWarnings()).toEqual([]);
      ime.value = "插入";
      ime.dispatchEvent(new Event("input"));
      editor.setReadOnly(true);
      expect(editor.getDocSaveWarnings()).toEqual([risk]);
      const edited = await read();
      expect(new CompoundFile(edited).has(storage)).toBe(false);
      expect((await new DocReader().read(edited)).document.paragraphText().join("")).toContain("插入");
      expect(onExportWarnings).toHaveBeenCalledWith([risk]);
      editor.setReadOnly(false);
      key("z");
      expect(editor.getDocSaveWarnings()).toEqual([]);
      expect(new Uint8Array(await read())).toEqual(new Uint8Array(original));
      expect(onExportWarnings).toHaveBeenCalledTimes(1);
      key("y");
      expect(editor.getDocSaveWarnings()).toEqual([risk]);
      expect((await new DocReader().read(await read())).document.paragraphText().join("")).toContain("插入");
      key("z");
      container.querySelector<HTMLButtonElement>("[data-tab=review]")!.click();
      container.querySelector<HTMLButtonElement>("[data-act=track-revisions]")!.click();
      expect((await new DocReader().read(await read())).document.trackRevisions).toBe(true);
    } finally {
      editor.destroy();
      setLocale(previousLocale);
      container.remove();
      canvas.mockRestore();
    }
  });

  it("更新 DOC 目录后撤销恢复原始页码，重做再次使用网页页码", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const editor = createWordEditor(container);
    const ime = container.querySelector<HTMLTextAreaElement>(".ho-word-ime")!;
    const key = (key: string) => ime.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: true, bubbles: true }));
    const page = async () => {
      const saved = await editor.exportFile();
      const { document: result } = await new DocReader().read(await saved.arrayBuffer());
      expect(result.paragraphs.head!.data.getFullText()).toContain("编辑");
      return result.paragraphs.toArray().find(p => p.toc?.role === "entry")?.toc?.pageText;
    };
    try {
      const doc = emptyDoc();
      const heading = new Paragraph(2);
      heading.attrs.outlineLevel = 1;
      heading.addBlock(Object.assign(new Block(), { text: "标题" }));
      doc.addParagraph(heading);
      syncToc(doc, heading);
      doc.paragraphs.toArray()[2].toc!.pageText = "38";
      await editor.open(new File([new DocWriter().write(doc)], "目录.doc"));
      ime.value = "编辑";
      ime.dispatchEvent(new Event("input"));
      expect(await page()).toBe("38");
      container.querySelector<HTMLButtonElement>("[data-tab=references]")!.click();
      container.querySelector<HTMLButtonElement>("[data-reference-action=update-toc]")!.click();
      expect(await page()).toBe("1");
      key("z");
      expect(await page()).toBe("38");
      key("y");
      expect(await page()).toBe("1");
    } finally {
      editor.destroy();
      container.remove();
      canvas.mockRestore();
    }
  });

  it("仅接收 DOCX 的宿主可覆盖保存、快捷键和默认导出，显式格式优先", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const saved: File[] = [];
    const editor = createWordEditor(container, { defaultSaveFormat: "docx", onSave: file => { saved.push(file); } });
    try {
      await editor.open(new File([legacyDocFixture()], "输入.DOC"));
      const file = await editor.exportFile();
      expect(file.name).toBe("输入.docx");
      expect(file.type).toBe("application/vnd.openxmlformats-officedocument.wordprocessingml.document");
      expect([...new Uint8Array(await file.arrayBuffer()).slice(0, 4)]).toEqual([80, 75, 3, 4]);
      expect((await editor.exportFile("doc")).name).toBe("输入.doc");
      container.querySelector<HTMLButtonElement>("[data-act=save]")!.click();
      await vi.waitFor(() => expect(saved).toHaveLength(1));
      container.querySelector(".ho-word-ime")!.dispatchEvent(new KeyboardEvent("keydown", { key: "s", metaKey: true, bubbles: true }));
      await vi.waitFor(() => expect(saved).toHaveLength(2));
      for (const f of saved) {
        expect(f.type).toBe(file.type);
        expect((await new DocxReader().read(await f.arrayBuffer())).paragraphText()).toEqual(["Hi\t江西\n正文"]);
      }
    } finally {
      editor.destroy();
      container.remove();
      canvas.mockRestore();
    }
  });

  it("DOCX 公式另存 DOC 失败时不上交文件，原格式仍可保存", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const onSave = vi.fn(), onError = vi.fn();
    const editor = createWordEditor(container, { onSave, onError });
    try {
      const model = emptyDoc();
      model.paragraphs.head!.data.blocks[0].mathXml = '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>';
      await editor.open(new File([await new DocxWriter().write(model)], "公式.docx"));
      expect(editor.getDocSaveWarnings()).toContain("公式");
      container.querySelector<HTMLButtonElement>("[data-act=save-doc]")!.click();
      await vi.waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
      expect(onSave).not.toHaveBeenCalled();
      await expect(editor.exportFile("doc")).rejects.toThrow(/DOCX/);
      const file = await editor.exportFile();
      expect(file.name).toBe("公式.docx");
      const reloaded = await new DocxReader().read(await file.arrayBuffer());
      expect(reloaded.paragraphs.head!.data.blocks[0].mathXml).toContain("oMath");
    } finally {
      editor.destroy();
      container.remove();
      canvas.mockRestore();
    }
  });

  it("DOC 原件不提示重建风险，编辑后按当前语言提示并通知宿主", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const previousLocale = currentLocale();
    const onExportWarnings = vi.fn();
    const editor = createWordEditor(container, { locale: "zh-CN", onExportWarnings });
    try {
      const doc = new Document();
      const p = new Paragraph(1);
      p.addBlock(Object.assign(new Block(), { text: "测试" }));
      doc.addParagraph(p);
      const file = new CompoundFile(new DocWriter().write(doc));
      const data = writeCompound(file.read("WordDocument")!, file.read("1Table")!, file.read("Data")!, { summary: Uint8Array.of(1) });
      await editor.open(new File([data], "测试.doc"));
      expect(editor.getDocSaveWarnings()).toEqual([]);
      await editor.exportFile();
      expect(onExportWarnings).not.toHaveBeenCalled();
      const ime = container.querySelector<HTMLTextAreaElement>(".ho-word-ime")!;
      ime.value = "新增";
      ime.dispatchEvent(new Event("input"));
      expect(editor.getDocSaveWarnings()).toEqual(["部分文档属性"]);
      await editor.exportFile("docx");
      expect(onExportWarnings).not.toHaveBeenCalled();
      editor.setLocale("en");
      await editor.exportFile();
      expect(onExportWarnings).toHaveBeenCalledWith(["some document properties"]);
      expect(container.querySelector(".ho-word-open-feedback")?.textContent).toContain("some document properties");
      editor.newDocument();
      expect(editor.getDocSaveWarnings()).toEqual([]);
    } finally {
      editor.destroy();
      setLocale(previousLocale);
      container.remove();
      canvas.mockRestore();
    }
  });

  it("浏览期间可查找、缩放和复制，不改变正文、格式和撤销记录", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const previousLocale = currentLocale();
    const onChange = vi.fn();
    const onSave = vi.fn();
    const editor = createWordEditor(container, { onChange, onSave });
    const get = (selector: string) => container.querySelector<HTMLElement>(selector)!;
    const ime = get(".ho-word-ime") as HTMLTextAreaElement;
    const press = (key: string, ctrlKey = false) =>
      ime.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey, bubbles: true, cancelable: true }));
    const bodyXml = async () => (await DocxPackage.open(await (await editor.exportFile()).arrayBuffer())).xml("word/document.xml");
    try {
      ime.value = "浏览测试";
      ime.dispatchEvent(new Event("input"));
      const before = await bodyXml();
      expect(before).toContain("浏览测试");
      onChange.mockClear();
      get("[data-tab=view]").click();
      get("[data-view-action=read]").click();
      expect(editor.isReadOnly()).toBe(true);
      expect(ime.readOnly).toBe(true);
      expect(get(".ho-word-caret").hidden).toBe(true);
      expect(get(".ho-word-tabs").hidden).toBe(true);
      expect(get(".ho-word-reading-tools").hidden).toBe(false);
      expect(container.querySelector("[data-page]:not([hidden])")).toBeNull();
      expect(get("[data-act=save]").hidden).toBe(true);
      expect(get("[data-act=print]").hidden).toBe(false);

      ime.value = "不可写";
      ime.dispatchEvent(new Event("input"));
      ime.dispatchEvent(new CompositionEvent("compositionend", { data: "输入" }));
      expect(ime.dispatchEvent(new Event("paste", { cancelable: true }))).toBe(false);
      for (const key of ["Enter", "Backspace", "Delete"]) expect(press(key)).toBe(false);
      for (const key of ["b", "x", "z", "y", "s", "v"]) expect(press(key, true)).toBe(false);
      get("[data-act=bold]").click();
      get("[data-reading=width]").click();
      expect(get("[data-reading=width]").getAttribute("aria-pressed")).toBe("true");
      get(".ho-word-scroll").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true }));
      expect(Array.from(container.querySelectorAll<HTMLElement>(".ho-word-contextmenu [data-act]"),
        button => button.dataset.act)).toEqual(["copy", "find"]);
      press("Escape");
      expect(get(".ho-word-contextmenu").hidden).toBe(true);
      expect(editor.isReadOnly()).toBe(true);
      press("h", true);
      expect(get("[data-findbar]").hidden).toBe(true);
      expect(document.activeElement).toBe(get('.ho-word-navigation input[type="search"]'));
      document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
      expect(get(".ho-word-navigation").hidden).toBe(true);
      expect(editor.isReadOnly()).toBe(true);
      expect(await bodyXml()).toBe(before);
      expect(onChange).not.toHaveBeenCalled();
      expect(onSave).not.toHaveBeenCalled();

      press("Escape");
      expect(editor.isReadOnly()).toBe(false);
      expect(ime.readOnly).toBe(false);
      expect(get("[data-page=view]").hidden).toBe(false);
      press("z", true);
      expect(await bodyXml()).not.toContain("浏览测试");
      press("y", true);
      expect(await bodyXml()).toBe(before);
    } finally {
      editor.destroy();
      setLocale(previousLocale);
      container.remove();
      canvas.mockRestore();
    }
  });

  it("宿主锁定浏览模式后，切换语言、打开文档和快捷键都不能解锁", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const previousLocale = currentLocale();
    const editor = createWordEditor(container, { readOnly: true, topBar: { open: false } });
    const get = (selector: string) => container.querySelector<HTMLElement>(selector)!;
    try {
      expect(editor.isReadOnly()).toBe(true);
      editor.setLocale("en");
      await editor.open(await editor.exportFile());
      editor.setTopBar({ save: true, print: false });
      expect(get(".ho-word-reading-tools strong").textContent).toBe("Viewing");
      expect(get("[data-reading=edit]").hidden).toBe(true);
      get("[data-reading=edit]").click();
      get(".ho-word-ime").dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      expect(editor.isReadOnly()).toBe(true);
      expect(get("[data-act=open]").hidden).toBe(true);
      expect(get("[data-act=print]").hidden).toBe(true);
      expect(get("[data-act=save]").hidden).toBe(true);
      editor.setReadOnly(false);
      expect(editor.isReadOnly()).toBe(false);
      expect(get("[data-act=save]").hidden).toBe(false);
      expect(get("[data-act=print]").hidden).toBe(true);
      get("[data-tab=view]").click();
      get("[data-view-action=read]").click();
      get("[data-reading=edit]").click();
      expect(editor.isReadOnly()).toBe(false);
    } finally {
      editor.destroy();
      setLocale(previousLocale);
      container.remove();
      canvas.mockRestore();
    }
  });

  it("applies independent top bar settings before and after changing language", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const previousLocale = currentLocale();
    const editor = createWordEditor(container, {
      locale: "en",
      topBar: { open: false, print: false, locale: false },
    });
    const topBar = () => container.querySelector<HTMLElement>(".ho-word-qat")!;
    const visibleControls = () => Array.from(
      topBar().querySelectorAll<HTMLElement>("[data-top-bar-control]:not([hidden])"),
      (control) => control.dataset.topBarControl,
    );
    const visibleSeparators = () => topBar().querySelectorAll(".ho-word-qat-split:not([hidden])").length;
    try {
      expect(topBar().querySelector('[data-select="zoom"]')).toBeNull();
      expect(visibleControls()).toEqual(["undo", "redo", "new", "save", "saveAs"]);
      for (const button of container.querySelectorAll(".ho-word-qat > button, .ho-word-reading-tools button")) {
        expect(button.querySelector("svg")).not.toBeNull();
        expect(button.textContent?.trim()).toBe("");
        expect(button.getAttribute("aria-label")).toBeTruthy();
        expect(button.getAttribute("title")).toBeTruthy();
      }
      expect(visibleSeparators()).toBe(1);

      editor.setTopBar({ undo: false, redo: false, new: false, save: false });
      expect(topBar().hidden).toBe(true);
      expect(visibleControls()).toEqual([]);
      expect(visibleSeparators()).toBe(0);
      expect((await editor.exportFile()).name).toBe("Untitled Document.docx");

      editor.setTopBar({ save: true, locale: true, zoom: true });
      editor.setLocale("zh-CN");
      editor.newDocument();
      expect(topBar().hidden).toBe(false);
      expect(visibleControls()).toEqual(["save", "saveAs", "locale"]);
      expect(container.querySelector('[data-zoom="reset"]')).not.toBeNull();
      expect(visibleSeparators()).toBe(1);
      expect(topBar().querySelector('[data-act="save"]')?.getAttribute("aria-label")).toBe("保存");
      expect(container.querySelector('[data-tab="home"]')?.textContent).toBe("开始");
    } finally {
      editor.destroy();
      setLocale(previousLocale);
      container.remove();
      canvas.mockRestore();
    }
  });

  it("preserves the host page and releases a pending import on teardown", async () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    const existing = document.createElement("input");
    container.append(existing);
    document.body.append(container);
    existing.focus();
    const previousLocale = currentLocale();
    const pageLanguage = document.documentElement.lang;
    const editor = createWordEditor(container, { locale: "en" });
    try {
      expect(document.activeElement).toBe(existing);
      expect(document.documentElement.lang).toBe(pageLanguage);
      expect(container.querySelector(".ho-word-app")?.getAttribute("lang")).toBe("en");
      expect(createWordEditor.bind(null, container)).toThrow(/already mounted/);

      const outside = new KeyboardEvent("keydown", { key: "f", ctrlKey: true, bubbles: true, cancelable: true });
      existing.dispatchEvent(outside);
      expect(outside.defaultPrevented).toBe(false);

      const exported = await editor.exportFile();
      expect(exported.name).toBe("Untitled Document.docx");
      expect((await new DocxReader().read(await exported.arrayBuffer())).props.language).toBe("en");

      const file = new File([], "late.docx");
      let finishRead!: (data: ArrayBuffer) => void;
      const read = new Promise<ArrayBuffer>((resolve) => { finishRead = resolve; });
      vi.spyOn(file, "arrayBuffer").mockReturnValue(read);
      const rejected = expect(editor.open(file)).rejects.toMatchObject({ name: "AbortError" });
      editor.destroy();
      finishRead(new ArrayBuffer(0));
      await rejected;
      expect([...container.children]).toEqual([existing]);
      expect(container.querySelector(".ho-word-color-dialog")).toBeNull();
      const next = createWordEditor(container);
      next.destroy();
    } finally {
      editor.destroy();
      setLocale(previousLocale);
      container.remove();
      canvas.mockRestore();
    }
  });
});

describe("Workspace 视图与导航", () => {
  it("浏览模式允许复制选区，阻止撤销和编辑命令，切回后恢复批注草稿", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    const doc = emptyDoc();
    try {
      workspace.load(doc);
      workspace.history.do(new InsertCommand(workspace, "原文"));
      const words = doc.words;
      workspace.selection.setFlow(new CaretPos({ slot: "body" }, words.head, false),
        new CaretPos({ slot: "body" }, words.tail, true));
      workspace.beginComment();
      const draft = host.querySelector<HTMLTextAreaElement>("[data-comment-text]")!;
      draft.value = "尚未提交";
      workspace.setReadOnly(true);
      expect(host.querySelector("[data-comment-form]:not([hidden])")).toBeNull();
      expect(workspace.history.undo()).toBe(false);
      workspace.history.do(new InsertCommand(workspace, "改写"));
      expect(doc.paragraphs.head!.data.getFullText()).toBe("原文");
      const copy = vi.spyOn(workspace.clipboard, "write").mockResolvedValue();
      host.querySelector(".ho-word-ime")!.dispatchEvent(new KeyboardEvent("keydown", { key: "c", ctrlKey: true }));
      expect(copy.mock.calls[0][0].text).toContain("原文");
      workspace.setReadOnly(false);
      expect(host.querySelector<HTMLTextAreaElement>("[data-comment-text]")?.value).toBe("尚未提交");
      expect(workspace.history.canUndo()).toBe(true);
    } finally {
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });

  it("通过视图显示标尺，随页面移动并将拖动保存为一次可撤销的段落格式修改", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    const ribbonHost = document.createElement("div");
    document.body.append(ribbonHost, host);
    const workspace = new Workspace(host);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 1100 }, clientHeight: { value: 520 } });
    const doc = emptyDoc();
    const paragraph = doc.paragraphs.head!.data;
    paragraph.attrs.firstLineTwip = pxToTwip(cmToPx(0.5));
    workspace.load(doc);
    const ribbon = new Ribbon(ribbonHost, {
      formatState: () => workspace.formatState(""),
      view: workspace,
    } as unknown as RibbonHost);
    const detach = workspace.onUi(() => ribbon.sync());
    try {
      ribbonHost.querySelector<HTMLButtonElement>("[data-tab=view]")!.click();
      const checkbox = ribbonHost.querySelector<HTMLInputElement>("[data-view-option=ruler]")!;
      const rulers = host.querySelector<HTMLElement>(".ho-word-rulers")!;
      const guide = host.querySelector<HTMLElement>(".ho-word-ruler-guide")!;
      const left = rulers.querySelector<HTMLButtonElement>("[data-indent=left]")!;
      expect(rulers.hidden).toBe(true);
      checkbox.click();
      expect(checkbox.checked).toBe(true);
      expect(rulers.hidden).toBe(false);
      workspace.setZoom(1.5);
      const beforeScroll = parseFloat(left.style.left);
      scroll.scrollLeft += 90;
      workspace.paint();
      expect(parseFloat(left.style.left)).toBeCloseTo(beforeScroll - 90);

      const start = 200;
      const end = start + cmToPx(2) * workspace.viewport.zoom;
      const pointer = (type: string, clientX: number) => {
        left.dispatchEvent(new PointerEvent(type, { clientX, pointerId: 1, button: 0, bubbles: true }));
      };
      pointer("pointerdown", start);
      pointer("pointermove", end);
      expect(guide.hidden).toBe(false);
      expect(paragraph.attrs.leftTwip).toBeUndefined();
      pointer("pointerup", end);
      expect(guide.hidden).toBe(true);
      const indent = pxToTwip(cmToPx(2));
      expect(paragraph.attrs.leftTwip).toBe(indent);
      expect(workspace.history.undo()).toBe(true);
      expect(paragraph.attrs.leftTwip).toBeUndefined();
      expect(workspace.history.canUndo()).toBe(false);
      expect(workspace.history.redo()).toBe(true);

      const hanging = rulers.querySelector<HTMLButtonElement>("[data-indent=hanging]")!;
      hanging.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", shiftKey: true, bubbles: true }));
      expect(paragraph.attrs.leftTwip).toBe(pxToTwip(cmToPx(2.5)));
      expect(paragraph.attrs.firstLineTwip).toBe(0);
      const right = rulers.querySelector<HTMLButtonElement>("[data-indent=right]")!;
      expect(right.getAttribute("aria-valuenow")).toBe("0.00");
      right.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowLeft", shiftKey: true, bubbles: true }));
      expect(right.getAttribute("aria-valuenow")).toBe("0.50");
      const saved = await new DocxReader().read(await workspace.exportDocx());
      expect(saved.paragraphs.head!.data.attrs.leftTwip).toBe(paragraph.attrs.leftTwip);
      expect(saved.paragraphs.head!.data.attrs.firstLineTwip).toBe(0);
      expect(saved.paragraphs.head!.data.attrs.rightTwip).toBe(paragraph.attrs.rightTwip);

      workspace.setFocusMode(true);
      expect(rulers.hidden).toBe(true);
      workspace.setFocusMode(false);
      expect(rulers.hidden).toBe(false);
      checkbox.click();
      expect(rulers.hidden).toBe(true);
    } finally {
      detach();
      ribbon.destroy();
      workspace.dispose();
      host.remove();
      ribbonHost.remove();
      canvas.mockRestore();
    }
  });

  it("纵横纵混排在缩放、表格点击和文字撤销后保持逐页定位", () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    try {
      const sect = (wide: boolean) => `<w:sectPr><w:pgSz w:w="${wide ? 9000 : 6000}" w:h="${wide ? 6000 : 9000}"/>
        <w:pgMar w:left="600" w:right="900" w:top="600" w:bottom="600"/></w:sectPr>`;
      const doc = new DocxReader().readPackage(DocxPackage.fromParts({ texts: {
        "word/document.xml": `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
          <w:p><w:pPr>${sect(false)}</w:pPr><w:r><w:t>首页</w:t></w:r></w:p>
          <w:tbl><w:tblGrid><w:gridCol w:w="7500"/></w:tblGrid>
            <w:tr><w:tc><w:p><w:r><w:t>横向宽表</w:t></w:r></w:p></w:tc></w:tr>
          </w:tbl>
          <w:p><w:pPr>${sect(true)}</w:pPr><w:r><w:t>横向正文</w:t></w:r></w:p>
          <w:p><w:r><w:t>末页</w:t></w:r></w:p>${sect(false)}
        </w:body></w:document>`,
      } }));
      workspace.load(doc);
      const last = doc.paragraphs.tail!.data;
      for (const zoom of [0.75, 1, 1.5]) {
        workspace.setZoom(zoom);
        const ctx = workspace.hitContext();
        expect(ctx.origins).toHaveLength(3);
        const wide = ctx.origins[1];
        const table = workspace.hitTester.hit(wide.x + 52, wide.y + 50, ctx);
        expect(table?.story.slot).toBe("cell");
        const end = ctx.origins[2];
        const hit = workspace.hitTester.hit(end.x + 42, end.y + 45, ctx);
        expect(hit?.node?.data.paragraph).toBe(last);
        workspace.selection.collapse(hit!);
        workspace.history.do(new InsertCommand(workspace, "补"));
        expect(last.getFullText()).toContain("补");
        expect(workspace.history.undo()).toBe(true);
        expect(last.getFullText()).toBe("末页");
        expect(last.lines[0].pageIndex).toBe(2);
        expect(last.lines[0].top).toBe(840);
      }
    } finally {
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });

  it("在视图菜单打开导航，折叠和跳转标题、浏览页面、搜索并随编辑刷新", () => {
    const canvas = stubCanvas2d();
    const app = document.createElement("div");
    app.className = "ho-word-app";
    const host = document.createElement("div");
    const ribbonHost = document.createElement("div");
    app.append(ribbonHost, host);
    document.body.append(app);
    const workspace = new Workspace(host);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 1100, configurable: true }, clientHeight: { value: 520 } });
    const doc = new Document();
    for (const [index, title] of ["设计方案", "方案说明", "测试方案"].entries()) {
      const paragraph = new Paragraph(index + 1);
      paragraph.attrs.outlineLevel = index === 1 ? 2 : 1;
      if (index) paragraph.attrs.pageBreakBefore = "1";
      paragraph.addBlock(Object.assign(new Block(), { text: title }));
      doc.addParagraph(paragraph);
    }
    const frames: FrameRequestCallback[] = [];
    const raf = vi.spyOn(window, "requestAnimationFrame").mockImplementation((callback) => frames.push(callback));
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    workspace.load(doc);
    const ribbon = new Ribbon(ribbonHost, {
      formatState: () => workspace.formatState(""),
      view: workspace,
    } as unknown as RibbonHost);
    const detach = workspace.onUi(() => ribbon.sync());
    const nav = host.querySelector<HTMLElement>(".ho-word-navigation")!;
    const select = (selector: string) => nav.querySelector<HTMLButtonElement>(selector)!;
    const runFrames = () => frames.splice(0).forEach((callback) => callback(0));
    try {
      ribbonHost.querySelector<HTMLButtonElement>("[data-tab=view]")!.click();
      const checkbox = ribbonHost.querySelector<HTMLInputElement>("[data-view-option=navigation]")!;
      checkbox.click();
      expect(checkbox.checked).toBe(true);
      expect(nav.hidden).toBe(false);
      expect(nav.querySelectorAll("[data-nav-heading]")).toHaveLength(3);
      select("[data-nav-expand]").click();
      expect(nav.querySelectorAll("[data-nav-heading]")).toHaveLength(2);
      select("[data-nav-expand]").click();
      select("[data-nav-heading='1']").click();
      expect(scroll.scrollTop).toBeGreaterThan(workspace.pageSetup.height);
      expect(workspace.selection.caret()?.node?.data.paragraph?.getFullText()).toBe("方案说明");
      expect(select("[data-nav-heading='1']").getAttribute("aria-current")).toBe("true");

      select("[data-nav-tab=pages]").click();
      runFrames();
      select("[data-nav-page='3']").click();
      expect(workspace.viewportPage()).toBe(3);
      window.visualViewport?.dispatchEvent(new Event("resize"));
      expect(workspace.viewportPage()).toBe(3);
      expect(select("[data-nav-page='3']").getAttribute("aria-current")).toBe("page");
      expect(nav.querySelectorAll("[data-nav-page] canvas").length).toBeGreaterThan(0);
      Object.defineProperty(scroll, "clientWidth", { value: 620, configurable: true });
      workspace.resizeViewport();
      expect(workspace.viewportPage()).toBe(3);
      Object.defineProperty(scroll, "clientWidth", { value: 1100, configurable: true });
      workspace.resizeViewport();
      expect(workspace.viewportPage()).toBe(3);

      ribbon.openFind();
      const input = nav.querySelector<HTMLInputElement>('input[type="search"]')!;
      expect(document.activeElement).toBe(input);
      input.value = "方案";
      input.dispatchEvent(new Event("input", { bubbles: true }));
      vi.advanceTimersByTime(140);
      expect(nav.querySelectorAll("[data-nav-result]")).toHaveLength(3);
      input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
      expect(nav.querySelector("[data-nav-result][aria-current=true] mark")?.textContent).toBe("方案");
      expect(workspace.selection.caret()?.node?.data.paragraph?.getFullText()).toBe("设计方案");
      expect(document.activeElement).toBe(input);

      select("[data-nav-tab=headings]").click();
      const heading = doc.paragraphs.tail!.data;
      workspace.selection.collapse(new CaretPos({ slot: "body" }, doc.words.tail));
      workspace.history.do(new InsertCommand(workspace, "补充"));
      vi.advanceTimersByTime(160);
      expect(select("[data-nav-heading='2']").textContent).toBe(heading.getFullText());
      ribbonHost.querySelector<HTMLButtonElement>("[data-view-action=page]")!.click();
      expect(workspace.viewState().zoomMode).toBe("page");
      expect(workspace.viewport.zoom).toBeLessThan(1);

      ribbonHost.querySelector<HTMLButtonElement>("[data-view-action=focus]")!.click();
      expect(app.classList.contains("is-focus-mode")).toBe(true);
      document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      expect(app.classList.contains("is-focus-mode")).toBe(false);
      workspace.load(emptyDoc());
      expect(nav.querySelectorAll("[data-nav-heading]")).toHaveLength(0);
      expect(input.value).toBe("");
    } finally {
      detach();
      ribbon.destroy();
      workspace.dispose();
      app.remove();
      vi.useRealTimers();
      raf.mockRestore();
      canvas.mockRestore();
    }
  });
});

describe("Workspace 引用", () => {
  it("保留切换语言前的文档、光标与撤销记录，并以文档语言生成引用文字", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    const previousLocale = currentLocale();
    try {
      setLocale("en");
      workspace.newBlank("en");
      const model = workspace.bodyDocument()!;
      const input = host.querySelector(".ho-word-ime");
      workspace.history.do(new InsertCommand(workspace, "研究方法 Research methods"));
      const caret = workspace.selection.caret();

      setLocale("zh-CN");
      workspace.refreshLocale();
      expect(workspace.bodyDocument()).toBe(model);
      expect(host.querySelector(".ho-word-ime")).toBe(input);
      expect(workspace.selection.caret()).toBe(caret);
      expect(workspace.history.undo()).toBe(true);
      expect(workspace.history.redo()).toBe(true);
      expect(model.paragraphs.head?.data.getFullText()).toContain("研究方法 Research methods");

      workspace.applyFormat({ type: "style", value: "heading1" });
      expect(workspace.insertCaption("Figure", "结构示意")).toBe(true);
      workspace.insertToc();
      const saved = await new DocxReader().read(await workspace.exportDocx());
      expect(saved.props.language).toBe("en");
      const text = saved.paragraphs.toArray().map((paragraph) => paragraph.getFullText()).join("\n");
      expect(text).toContain("Table of Contents");
      expect(text).toContain("Figure 1 结构示意");
      expect(text).toContain("研究方法 Research methods");
    } finally {
      setLocale(previousLocale);
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });

  it("插入和更新书目、题注和页码引用，支持撤销及 DOCX 重新打开", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    try {
      const model = new Document();
      const heading = new Paragraph(1);
      heading.attrs.outlineLevel = 1;
      heading.addBlock(Object.assign(new Block(), { text: "研究方法" }));
      const text = new Paragraph(2);
      text.addBlock(Object.assign(new Block(), { text: "参见" }));
      model.addParagraph(heading);
      model.addParagraph(text);
      workspace.load(model);
      const moveToText = () => {
        let node = model.words.head;
        while (node && (node.data.paragraph !== text || !node.data.isEnterChar())) node = node.next;
        workspace.selection.collapse(new CaretPos({ slot: "body" }, node));
      };
      moveToText();
      expect(workspace.insertCitation({
        type: "Book", title: "研究基础", author: "Li, Ming", year: "2024", container: "示例出版社", url: "",
      })).toBe(true);
      expect(workspace.insertCitation("Ref1")).toBe(true);
      expect(model.citationSources).toHaveLength(1);
      expect(text.blocks.filter((block) => block.field === "CITATION").map((block) => block.text)).toEqual(["(Li, 2024)", "(Li, 2024)"]);
      expect(workspace.insertBibliography()).toBe(true);
      expect(workspace.insertCaption("Figure", "书目之后")).toBe(true);
      expect(model.paragraphs.toArray().find((item) => item.bibliography?.end)?.getNextParagraph()?.getFullText()).toContain("书目之后");
      workspace.history.undo();
      workspace.setCitationStyle("MLA");
      expect(text.blocks.filter((block) => block.field === "CITATION").map((block) => block.text)).toEqual(["(Li)", "(Li)"]);
      expect(workspace.insertBibliography()).toBe(true);
      expect(model.paragraphs.toArray().filter((item) => item.bibliography?.start)).toHaveLength(1);
      workspace.history.undo();
      expect(model.paragraphs.toArray().find((item) => item.bibliography?.start)?.getFullText()).toContain("Li, M.");
      workspace.history.redo();
      expect(model.paragraphs.toArray().find((item) => item.bibliography?.start)?.getFullText()).toContain("Li, Ming.");

      moveToText();
      workspace.addFootnote("脚注内容");
      workspace.addFootnote("尾注第一行\n尾注第二行", "endnote");
      expect(workspace.insertCrossReference(1, "page")).toBe(true);
      expect(text.blocks.find((block) => block.field === "PAGEREF")?.fieldInstr).toContain(heading.bookmarks[0]);
      expect(workspace.insertCaption("Figure", "系统架构")).toBe(true);
      workspace.insertToc();
      expect(model.paragraphs.toArray().some((item) => item.toc?.role === "start")).toBe(true);
      workspace.history.undo();
      workspace.history.undo();
      expect(model.paragraphs.toArray().some((item) => item.getFullText().includes("系统架构"))).toBe(false);
      workspace.history.redo();
      workspace.history.redo();
      expect(workspace.insertFigureList()).toBe(true);

      const data = await workspace.exportDocx();
      const pack = await DocxPackage.open(data);
      expect(pack.xml("word/document.xml")).toContain("BIBLIOGRAPHY");
      expect(pack.xml("word/document.xml")?.match(/<w:fldSimple w:instr="CITATION/g)).toHaveLength(2);
      expect(pack.xml("word/document.xml")).toContain("w:endnoteReference");
      expect(pack.xml("customXml/item1.xml")).toContain("Ref1");
      const saved = await new DocxReader().read(data);
      expect(saved.citationStyle).toBe("MLA");
      expect(saved.citationSources[0]).toMatchObject({ title: "研究基础", author: "Li, Ming" });
      expect(saved.endnotes[0]?.text).toBe("尾注第一行\n尾注第二行");
      const paragraphs = saved.paragraphs.toArray();
      expect(paragraphs.some((item) => item.bibliography?.start)).toBe(true);
      const pageReference = paragraphs.flatMap((item) => item.blocks).find((block) => block.field === "PAGEREF");
      expect(paragraphs.some((item) => item.bookmarks.some((name) => pageReference?.fieldInstr?.includes(name)))).toBe(true);
    } finally {
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });
});

describe("Workspace 审阅", () => {
  it("从修订按钮开始记录输入、删除和替换，撤销和 DOCX 往返保留标记及设置", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    const ribbonHost = document.createElement("div");
    const statusHost = document.createElement("div");
    document.body.append(ribbonHost, host, statusHost);
    const workspace = new Workspace(host);
    const model = new Document();
    model.props.creator = "审阅人";
    const paragraph = new Paragraph(1);
    paragraph.addBlock(Object.assign(new Block(), { text: "甲乙丙", style: { bold: true } }));
    const imported = new Paragraph(2);
    imported.addBlock(Object.assign(new Block(), { text: "待确认", revision: { kind: "ins", id: "19" } }));
    model.addParagraph(paragraph);
    model.addParagraph(imported);
    workspace.load(model);
    const status = new StatusBar(statusHost, workspace);
    const ribbon = new Ribbon(ribbonHost, {
      formatState: () => workspace.formatState(""),
      reviewState: () => workspace.reviewState(),
      toggleTrackRevisions: () => workspace.toggleTrackRevisions(),
    } as RibbonHost);
    const detach = workspace.onUi(() => ribbon.sync());
    const track = ribbonHost.querySelector<HTMLButtonElement>("[data-act=track-revisions]")!;
    const indicator = statusHost.querySelector<HTMLElement>(".ho-word-statusbar-tracking")!;
    const input = host.querySelector<HTMLTextAreaElement>(".ho-word-ime")!;
    const story = { slot: "body" } as const;
    const marks = () => paragraph.blocks.filter((block) => block.revision)
      .map((block) => [block.text, block.revision?.kind]);
    try {
      ribbonHost.querySelector<HTMLButtonElement>("[data-tab=review]")!.click();
      expect(track.getAttribute("aria-pressed")).toBe("false");
      expect(indicator.hidden).toBe(true);
      track.click();
      expect(track.getAttribute("aria-pressed")).toBe("true");
      expect(indicator.hidden).toBe(false);
      expect(document.activeElement).toBe(input);

      const replaced = model.words.head!.next!;
      workspace.selection.setFlow(new CaretPos(story, replaced), new CaretPos(story, replaced, true));
      input.dispatchEvent(new CompositionEvent("compositionstart"));
      input.value = "新";
      input.dispatchEvent(new CompositionEvent("compositionend", { data: "新" }));
      input.dispatchEvent(new InputEvent("input"));
      expect(marks()).toEqual([["新", "ins"], ["乙", "del"]]);
      expect(paragraph.blocks.find((block) => block.text === "新")?.revision).toMatchObject({
        kind: "ins", id: "21", author: "审阅人",
      });
      workspace.history.undo();
      expect(paragraph.getFullText()).toBe("甲乙丙");
      expect(marks()).toEqual([]);
      workspace.history.redo();
      expect(marks()).toEqual([["新", "ins"], ["乙", "del"]]);

      input.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete" }));
      expect(marks()).toEqual([["新", "ins"], ["乙", "del"], ["丙", "del"]]);
      workspace.history.undo();
      expect(workspace.findNext({ text: "乙", matchCase: true }).total).toBe(0);
      expect(workspace.replaceAllMatches({ text: "甲", matchCase: true }, "今").replaced).toBe(1);
      expect(marks()).toEqual([["今", "ins"], ["甲", "del"], ["新", "ins"], ["乙", "del"]]);

      track.click();
      expect(indicator.hidden).toBe(true);
      let node = model.words.head;
      while (node && node.data.char !== "新") node = node.next;
      expect(node).not.toBeNull();
      workspace.selection.collapse(new CaretPos(story, node, true));
      input.value = "常";
      input.dispatchEvent(new InputEvent("input"));
      expect(paragraph.blocks.find((block) => block.text === "常")?.revision).toBeUndefined();
      const reader = new DocxReader();
      const paused = await reader.read(await workspace.exportDocx());
      expect(paused.trackRevisions).toBe(false);
      expect(paused.paragraphs.head?.data.blocks.filter((block) => block.revision)).toHaveLength(4);

      track.click();
      const saved = await reader.read(await workspace.exportDocx());
      expect(saved.trackRevisions).toBe(true);
      const deleted = saved.paragraphs.head?.data.blocks.find((block) => block.text === "乙");
      expect(deleted?.revision?.kind).toBe("del");
      expect(deleted?.style.bold).toBe(true);
      workspace.load(saved);
      expect(track.getAttribute("aria-pressed")).toBe("true");
      workspace.load(emptyDoc());
      expect(track.getAttribute("aria-pressed")).toBe("false");
    } finally {
      detach();
      status.dispose();
      ribbon.destroy();
      workspace.dispose();
      ribbonHost.remove();
      host.remove();
      statusHost.remove();
      canvas.mockRestore();
    }
  });

  it("从审阅选项卡跳转、显隐和删除批注，处理修订并显示字数", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    const ribbonHost = document.createElement("div");
    document.body.append(ribbonHost, host);
    const workspace = new Workspace(host);
    const scroll = host.querySelector(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 1160 }, clientHeight: { value: 550 } });
    const model = new Document();
    const paragraph = new Paragraph(1);
    for (const [text, attributes] of [
      ["说明 ", {}],
      ["新增", { commentIds: ["8"], revision: { kind: "ins", id: "1" }, style: { bold: true } }],
      ["1", { commentRef: "8" }],
      ["旧文", { revision: { kind: "del", id: "2" } }],
      [" Keep", { commentIds: ["9"] }],
      ["2", { commentRef: "9" }],
    ] as const) {
      paragraph.addBlock(Object.assign(new Block(), attributes, { text }));
    }
    model.addParagraph(paragraph);
    model.comments = [
      { id: "8", author: "甲", text: "说明新增内容" },
      { id: "9", author: "乙", text: "保留第二条批注" },
    ];
    workspace.load(model);
    const ribbon = new Ribbon(ribbonHost, {
      formatState: () => workspace.formatState(""),
      reviewState: () => workspace.reviewState(),
      reviewStats: () => ({ ...documentStats(model), pages: workspace.pageCount }),
      navigateComment: (direction) => workspace.navigateComment(direction),
      toggleComments: () => workspace.toggleComments(),
      deleteComment: () => workspace.deleteComment(),
      navigateRevision: (direction) => workspace.navigateRevision(direction),
      acceptRevision: () => workspace.acceptRevision(),
      rejectRevision: () => workspace.rejectRevision(),
    } as RibbonHost);
    const detach = workspace.onUi(() => ribbon.sync());
    const action = (name: string) => ribbonHost.querySelector<HTMLButtonElement>(`[data-page=review] [data-act=${name}]`)!;
    const margin = () => host.querySelectorAll("[data-margin-comment]");
    try {
      ribbonHost.querySelector<HTMLButtonElement>("[data-tab=review]")!.click();
      expect(action("delete-comment").disabled).toBe(true);
      expect(margin()).toHaveLength(2);
      action("next-comment").click();
      expect(host.querySelector("[data-margin-comment][aria-current]")?.getAttribute("data-margin-comment")).toBe("8");
      action("show-comments").click();
      expect(margin()).toHaveLength(0);
      action("next-comment").click();
      expect(margin()).toHaveLength(2);
      expect(host.querySelector("[data-margin-comment][aria-current]")?.getAttribute("data-margin-comment")).toBe("9");
      action("previous-comment").click();
      action("delete-comment").click();
      expect(model.comments.map(({ id }) => id)).toEqual(["9"]);
      expect(paragraph.blocks.filter(({ commentRef }) => commentRef).map(({ text }) => text)).toEqual(["1"]);
      expect(paragraph.blocks.some(({ commentIds }) => commentIds?.includes("8"))).toBe(false);
      workspace.history.undo();
      expect(paragraph.blocks.filter(({ commentRef }) => commentRef).map(({ text }) => text)).toEqual(["1", "2"]);
      workspace.history.redo();
      expect(margin()).toHaveLength(1);

      workspace.selection.collapse(new CaretPos({ slot: "body" }, model.words.head));
      workspace.onSelectionChange();
      action("next-revision").click();
      expect(workspace.selection.primaryRange()?.start.node?.data.block?.revision?.id).toBe("1");
      action("accept-revision").click();
      expect(paragraph.blocks.find(({ text }) => text === "新增")?.style.bold).toBe(true);
      action("next-revision").click();
      expect(workspace.selection.primaryRange()?.start.node?.data.block?.revision?.id).toBe("2");
      action("word-count").click();
      const dialog = ribbonHost.querySelector("dialog")!;
      expect(dialog.open).toBe(true);
      expect(dialog.querySelector("[data-review-stat=words]")?.textContent).toBe("5");
      expect(dialog.querySelector("[data-review-stat=characters]")?.textContent).toBe("8");
      dialog.close();
      action("reject-revision").click();
      expect(action("next-revision").disabled).toBe(true);
      expect(paragraph.getFullText()).toContain("旧文");
      const saved = await new DocxReader().read(await workspace.exportDocx());
      expect(saved.comments.map(({ id }) => id)).toEqual(["9"]);
      expect(saved.paragraphs.head?.data.blocks.some(({ revision }) => revision)).toBe(false);
    } finally {
      detach();
      ribbon.destroy();
      workspace.dispose();
      ribbonHost.remove();
      host.remove();
      canvas.mockRestore();
    }
  });
});

describe("Workspace 多页绘制", () => {
  it("批注正文随对应页面滚动，在纸面右侧错开并可回到原文", () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 1160 }, clientHeight: { value: 550 } });
    const model = new Document();
    model.comments = [
      { id: "1", author: "甲", text: "核对金额\n请附依据" },
      { id: "2", author: "乙", text: "同一处的第二条批注" },
      { id: "3", author: "丙", text: "第二页批注" },
    ];
    for (let pageIndex = 0; pageIndex < 2; pageIndex += 1) {
      const paragraph = new Paragraph(pageIndex + 1);
      if (pageIndex) paragraph.attrs.pageBreakBefore = "1";
      const block = new Block();
      block.text = `第${pageIndex + 1}页的原文`;
      block.commentIds = pageIndex ? ["3"] : ["1", "2"];
      paragraph.addBlock(block);
      model.addParagraph(paragraph);
    }
    let frame: FrameRequestCallback | undefined;
    const frames = vi.spyOn(window, "requestAnimationFrame").mockImplementation((callback) => {
      frame = callback;
      return 1;
    });
    try {
      workspace.load(model);
      const { origins, pageSetup } = workspace.hitContext();
      const margin = host.querySelector<HTMLElement>(".ho-word-comment-margin")!;
      const first = margin.querySelector<HTMLElement>('[data-comment-page="1"]')!;
      const [card, next] = first.querySelectorAll<HTMLButtonElement>(".ho-word-comment-card");
      expect(card.querySelector(".ho-word-comment-content")?.textContent).toBe("核对金额\n请附依据");
      expect(Number.parseFloat(first.style.left)).toBeGreaterThan((origins[0].x + pageSetup.width) * workspace.viewport.zoom);
      expect(Number.parseFloat(next.style.top)).toBeGreaterThan(Number.parseFloat(card.style.top));
      expect(margin.querySelector('[data-comment-page="2"]')).toBeNull();

      scroll.scrollTop = origins[1].y * workspace.viewport.zoom;
      scroll.dispatchEvent(new Event("scroll"));
      frame!(0);
      expect(margin.querySelector('[data-comment-page="1"]')).toBeNull();
      const second = margin.querySelector<HTMLElement>('[data-comment-page="2"]')!;
      expect(Number.parseFloat(second.style.top)).toBeCloseTo(origins[1].y * workspace.viewport.zoom);
      const target = second.querySelector<HTMLButtonElement>(".ho-word-comment-card")!;
      target.click();
      expect(workspace.selection.caret()?.node?.data.paragraph?.getFullText()).toBe("第2页的原文");
      expect(target.getAttribute("aria-current")).toBe("true");

      workspace.beginComment();
      const draft = margin.querySelector<HTMLFormElement>("[data-comment-form]")!;
      expect(draft.closest("[data-comment-page]")?.getAttribute("data-comment-page")).toBe("2");
      expect(document.activeElement).toBe(draft.querySelector("textarea"));
      expect(margin.querySelectorAll('[data-comment-page="2"] [data-margin-comment]')).toHaveLength(1);
      expect(model.comments).toHaveLength(3);

      workspace.load(emptyDoc());
      expect(margin.hidden).toBe(true);
      expect(margin.childElementCount).toBe(0);
    } finally {
      workspace.dispose();
      host.remove();
      frames.mockRestore();
      canvas.mockRestore();
    }
  });

  it("一帧合并多次滚动，按原页码绘制可见页，并独立刷新光标", () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.appendChild(host);
    const workspace = new Workspace(host);
    const statusHost = document.createElement("footer");
    host.after(statusHost);
    const status = new StatusBar(statusHost, workspace);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 1000 }, clientHeight: { value: 500 } });
    const model = new Document();
    for (let index = 0; index < 3; index += 1) {
      const paragraph = new Paragraph(index + 1);
      paragraph.attrs.pageBreakBefore = index ? "1" : undefined;
      const block = new Block();
      block.text = `第${index + 1}页`;
      paragraph.addBlock(block);
      model.addParagraph(paragraph);
    }
    const pagePaint = vi.spyOn(PagePainter.prototype, "paint");
    const linePaint = vi.spyOn(StoryPainter.prototype, "paintLine");
    const printCanvas = vi.spyOn(HTMLCanvasElement.prototype, "toDataURL").mockReturnValue("data:image/png;base64,");
    let frame: FrameRequestCallback | undefined;
    const request = vi.spyOn(window, "requestAnimationFrame").mockImplementation((callback) => {
      frame = callback;
      return 1;
    });
    try {
      workspace.load(model);
      expect(workspace.pageCount).toBe(3);
      expect(statusHost.textContent).toContain("第 1 页 / 共 3 页");
      expect(statusHost.textContent).toContain("9 个字符");
      expect(pagePaint.mock.calls.map((call) => call[4])).toEqual([0]);
      pagePaint.mockClear();
      linePaint.mockClear();

      const { origins, pageSetup } = workspace.hitContext();
      scroll.scrollTop = origins[1].y;
      scroll.dispatchEvent(new Event("scroll"));
      scroll.scrollTop = origins[2].y;
      scroll.dispatchEvent(new Event("scroll"));
      expect(workspace.viewport.scrollY).toBe(origins[2].y);
      expect(request).toHaveBeenCalledTimes(1);
      expect(pagePaint).not.toHaveBeenCalled();
      frame!(0);
      expect(pagePaint.mock.calls.map((call) => call[4])).toEqual([2]);
      expect(statusHost.textContent).toContain("第 3 页 / 共 3 页");
      const pageText = linePaint.mock.calls.filter((call) => call[1].length > 0);
      expect(pageText.map((call) => call[1].paragraph?.getFullText())).toContain("第3页");
      expect(pageText.every((call) => call[4] === 3 && call[5]?.values.NUMPAGES === "3")).toBe(true);

      const point = workspace.viewport.worldToCss(origins[2].x + pageSetup.contentLeft() + 4, origins[2].y + pageSetup.contentTop() + 5);
      const caret = workspace.hitClient(point.x, point.y);
      expect(caret?.node?.data.paragraph?.getFullText()).toBe("第3页");
      linePaint.mockClear();
      workspace.selection.collapse(caret!);
      workspace.onSelectionChange();
      expect(linePaint).not.toHaveBeenCalled();
      expect(host.querySelector<HTMLElement>(".ho-word-caret")?.hidden).toBe(false);

      host.querySelector(".ho-word-ime")!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight" }));
      expect(workspace.selection.caret()?.equals(caret!)).toBe(false);
      expect(linePaint).not.toHaveBeenCalled();

      workspace.setZoom(0.75);
      expect(statusHost.querySelector("input")?.getAttribute("aria-valuetext")).toBe("75%");
      pagePaint.mockClear();
      scroll.scrollTop = origins[2].y * 0.75;
      scroll.dispatchEvent(new Event("scroll"));
      frame!(0);
      expect(pagePaint.mock.calls.map((call) => call[4])).toEqual([2]);

      linePaint.mockClear();
      expect(workspace["renderPrintImages"]()).toHaveLength(3);
      const printedText = linePaint.mock.calls.filter((call) => call[1].length > 0);
      expect(printedText.map((call) => call[1].paragraph?.getFullText())).toEqual(["第1页", "第2页", "第3页"]);
    } finally {
      status.dispose();
      statusHost.remove();
      workspace.dispose();
      host.remove();
      request.mockRestore();
      printCanvas.mockRestore();
      linePaint.mockRestore();
      pagePaint.mockRestore();
      canvas.mockRestore();
    }
  });

  it("编辑后更新字符数，并将滑块、按钮和工作区缩放保持同步", () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    const statusHost = document.createElement("footer");
    document.body.append(host, statusHost);
    const workspace = new Workspace(host);
    const status = new StatusBar(statusHost, workspace);
    const steps: FrameRequestCallback[] = [];
    const frames = vi.spyOn(window, "requestAnimationFrame").mockImplementation((callback) => steps.push(callback));
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      workspace.load(emptyDoc());
      expect(statusHost.textContent).toContain("0 个字符");
      workspace.history.do(new InsertCommand(workspace, "中文 AB"));
      vi.advanceTimersByTime(150);
      expect(statusHost.textContent).toContain("4 个字符");
      workspace.history.undo();
      vi.advanceTimersByTime(150);
      expect(statusHost.textContent).toContain("0 个字符");

      const slider = statusHost.querySelector("input")!;
      slider.value = "127";
      slider.dispatchEvent(new Event("input"));
      slider.value = "140";
      slider.dispatchEvent(new Event("input"));
      expect(steps).toHaveLength(1);
      steps[0](0);
      expect(workspace.viewport.zoom).toBe(1.4);
      expect(statusHost.textContent).toContain("140%");
      statusHost.querySelector<HTMLButtonElement>('[data-zoom="in"]')!.click();
      expect(slider.value).toBe("150");
      statusHost.querySelector<HTMLButtonElement>('[data-zoom="reset"]')!.click();
      expect(workspace.viewport.zoom).toBe(1);
    } finally {
      status.dispose();
      workspace.dispose();
      host.remove();
      statusHost.remove();
      vi.useRealTimers();
      frames.mockRestore();
      canvas.mockRestore();
    }
  });
});

describe("Workspace 整表选择与操作", () => {
  it("单击插入批注在页面右侧编辑，提交后定位表格中的原选区并保存", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    const ribbonHost = document.createElement("div");
    document.body.append(ribbonHost, host);
    const workspace = new Workspace(host);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 1100 }, clientHeight: { value: 550 } });
    workspace.load(emptyDoc());
    workspace.insertTable(2, 2);
    const model = workspace.bodyDocument()!;
    const cell = model.paragraphs.toArray().find((p) => p.table)!.table!.rows[0].cells[0];
    const story = { slot: "cell", cell } as const;
    workspace.selection.collapse(new CaretPos(story, cell.document.words.head, false));
    workspace.history.do(new InsertCommand(workspace, "甲乙丙"));
    const selected = cell.document.words.head!.next!;
    workspace.selection.setFlow(new CaretPos(story, selected, false), new CaretPos(story, selected, true));
    const ribbon = new Ribbon(ribbonHost, {
      formatState: () => workspace.formatState(""),
      beginComment: () => workspace.beginComment(),
    } as RibbonHost);
    const detach = workspace.onUi(() => ribbon.sync());
    const button = (selector: string) => ribbonHost.querySelector<HTMLButtonElement>(selector)!;
    try {
      button("[data-tab=insert]").click();
      const insert = button("[data-act=new-comment]");
      const draft = () => host.querySelector<HTMLFormElement>(".ho-word-comment-margin [data-comment-form]");
      insert.click();
      expect(draft()?.closest("[data-comment-page]")?.getAttribute("data-comment-page")).toBe("1");
      const form = draft()!;
      const input = form.querySelector("textarea")!;
      expect(document.activeElement).toBe(input);
      expect(form.querySelector<HTMLButtonElement>('button[type="submit"]')?.disabled).toBe(true);
      input.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      expect(draft()).toBeNull();
      expect(workspace.selection.flow?.anchor.node).toBe(selected);
      expect(model.comments).toHaveLength(0);

      insert.click();
      const nextInput = draft()!.querySelector("textarea")!;
      nextInput.value = "核对金额\n补充出处";
      nextInput.dispatchEvent(new Event("input", { bubbles: true }));
      workspace.selection.collapse(new CaretPos({ slot: "body" }, model.words.tail, false));
      insert.click();
      expect(document.activeElement).toBe(nextInput);
      expect(draft()!.querySelector("textarea")?.value).toBe("核对金额\n补充出处");
      nextInput.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", ctrlKey: true, bubbles: true }));
      expect(draft()).toBeNull();
      expect(model.comments.map((item) => item.text)).toEqual(["核对金额\n补充出处"]);
      const card = host.querySelector<HTMLButtonElement>("button[data-margin-comment]")!;
      expect(card.querySelector(".ho-word-comment-content")?.textContent).toBe("核对金额\n补充出处");
      const blocks = cell.document.paragraphs.head!.data.blocks;
      expect(blocks.filter((item) => item.commentIds?.length).map((item) => item.text)).toEqual(["乙"]);

      workspace.selection.collapse(new CaretPos({ slot: "body" }, model.words.tail, false));
      card.click();
      expect(workspace.selection.caret()?.story).toEqual(story);
      expect(workspace.selection.caret()?.node?.data.char).toBe("乙");
      const reopened = await new DocxReader().read(await workspace.exportDocx());
      expect(reopened.comments[0]?.text).toBe("核对金额\n补充出处");
      const savedCell = reopened.paragraphs.toArray().find((p) => p.table)?.table?.rows[0].cells[0];
      const savedBlocks = savedCell?.document.paragraphs.head?.data.blocks ?? [];
      expect(savedBlocks.filter((item) => item.commentIds?.includes(reopened.comments[0].id)).map((item) => item.text)).toEqual(["乙"]);
      expect(savedBlocks.filter((item) => item.commentRef === reopened.comments[0].id)).toHaveLength(1);
      workspace.history.undo();
      expect(model.comments).toHaveLength(0);
      expect(host.querySelector(".ho-word-comment-card")).toBeNull();
      workspace.history.redo();
      expect(model.comments).toHaveLength(1);
      expect(host.querySelector(".ho-word-comment-card")).not.toBeNull();
    } finally {
      detach();
      ribbon.destroy();
      workspace.dispose();
      host.remove();
      ribbonHost.remove();
      canvas.mockRestore();
    }
  });

  it("表格属性按选区设置跨页断行，混合值、撤销和两种格式重开保留行标志", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    const ribbonHost = document.createElement("div");
    document.body.append(ribbonHost, host);
    const workspace = new Workspace(host);
    workspace.load(emptyDoc());
    workspace.insertTable(3, 2);
    const table = workspace.bodyDocument()!.paragraphs.toArray().find((p) => p.table)!.table!;
    const cell = table.rows[0].cells[0];
    const row = table.rows[0];
    row.cellMargin = { left: 24 };
    cell.margin = { right: 12 };
    workspace.selection.collapse(new CaretPos({ slot: "cell", cell }, cell.document.words.head, false));
    const ribbon = new Ribbon(ribbonHost, {
      formatState: () => workspace.formatState(""),
      applyTableLayout: (action) => workspace.applyTableLayout(action),
    } as RibbonHost);
    workspace.onUi(() => ribbon.sync());
    const button = (selector: string) => ribbonHost.querySelector<HTMLButtonElement>(selector)!;
    try {
      button("[data-tab=table]").click();
      expect(ribbonHost.querySelector("[data-page=table]")?.hasAttribute("hidden")).toBe(false);
      const more = button("[data-table-more] > [data-drop-toggle]");
      const open = () => {
        more.click();
        button("[data-table-more-section]").click();
        return ribbonHost.querySelector<HTMLSelectElement>('[name="rowBreak"]')!;
      };
      const apply = () => button("[data-table-tool=properties]").click();
      const flags = () => table.rows.map(r => r.keepOnPage);
      const control = open();
      expect(control.value).toBe("allow");
      control.value = "keep";
      apply();
      expect(flags()).toEqual([true, false, false]);
      workspace.history.undo();
      expect(flags()).toEqual([false, false, false]);
      workspace.history.redo();
      expect(flags()).toEqual([true, false, false]);
      const saved = await new DocxReader().read(await workspace.exportDocx());
      const doc = await new DocReader().read(new DocWriter().write(workspace.bodyDocument()!));
      for (const model of [saved, doc.document]) {
        expect(model.paragraphs.toArray().find(p => p.table)!.table!.rows.map(r => r.keepOnPage)).toEqual(flags());
      }

      row.legacyKeepOnPageOnly = true;
      workspace.applyTableLayout({ type: "select", scope: "column" });
      expect(open().value).toBe("");
      ribbonHost.querySelector<HTMLSelectElement>('[data-table-form="properties"] [name="align"]')!.value = "center";
      apply();
      expect(table.align).toBe("center");
      expect(flags()).toEqual([true, false, false]);
      expect(row.legacyKeepOnPageOnly).toBe(true);
      open().value = "allow";
      apply();
      expect(flags()).toEqual([false, false, false]);
      expect(row.legacyKeepOnPageOnly).toBe(false);
      workspace.history.undo();
      expect(flags()).toEqual([true, false, false]);
      expect(row.legacyKeepOnPageOnly).toBe(true);
      open().value = "keep";
      apply();
      expect(flags()).toEqual([true, true, true]);
      expect(row.legacyKeepOnPageOnly).toBe(true);
    } finally {
      ribbon.destroy();
      workspace.dispose();
      host.remove();
      ribbonHost.remove();
      canvas.mockRestore();
    }
  });

  it("表格布局菜单修改实际列宽和对齐，并可撤销及保存为 DOCX", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    const ribbonHost = document.createElement("div");
    document.body.append(ribbonHost, host);
    const workspace = new Workspace(host);
    workspace.load(emptyDoc());
    workspace.insertTable(3, 2);
    const table = workspace.bodyDocument()!.paragraphs.toArray().find((p) => p.table)!.table!;
    const cell = table.rows[0].cells[0];
    const row = table.rows[0];
    row.cellMargin = { left: 24 };
    cell.margin = { right: 12 };
    workspace.selection.collapse(new CaretPos({ slot: "cell", cell }, cell.document.words.head, false));
    const ribbon = new Ribbon(ribbonHost, {
      formatState: () => workspace.formatState(""),
      applyTableLayout: (action) => workspace.applyTableLayout(action),
    } as RibbonHost);
    workspace.onUi(() => ribbon.sync());
    const button = (selector: string) => ribbonHost.querySelector<HTMLButtonElement>(selector)!;
    try {
      button("[data-tab=table]").click();
      expect(ribbonHost.querySelector("[data-page=table]")?.hasAttribute("hidden")).toBe(false);
      expect(button("[data-table-tool=merge]").disabled).toBe(true);
      const oldWidths = [...table.columnWidths];
      const width = ribbonHost.querySelector<HTMLInputElement>("[data-table-dimension=width]")!;
      width.value = "3.00";
      width.dispatchEvent(new Event("change", { bubbles: true }));
      expect(table.columnWidths[0]).toBeCloseTo(113.386);
      expect(table.columnWidths[1]).toBeCloseTo(oldWidths[1]);
      workspace.history.undo();
      expect(table.columnWidths).toEqual(oldWidths);
      workspace.history.redo();
      expect(table.columnWidths[0]).toBeCloseTo(113.386);

      const align = button('[data-table-tool="align:right:bottom"]');
      align.click();
      expect(align.getAttribute("aria-pressed")).toBe("true");
      expect(cell.vAlign).toBe("bottom");
      expect(cell.document.paragraphs.head?.data.attrs.textAlign).toBe("right");
      workspace.history.undo();
      expect(align.getAttribute("aria-pressed")).toBe("false");
      workspace.history.redo();

      const more = button("[data-table-more] > [data-drop-toggle]");
      const sections = [...ribbonHost.querySelectorAll<HTMLButtonElement>("[data-table-more-section]")];
      const properties = sections.find((section) => section.textContent?.includes("表格属性"))!;
      const margins = sections.find((section) => section.textContent?.includes("单元格边距"))!;
      more.click();
      properties.click();
      expect(properties.getAttribute("aria-expanded")).toBe("true");
      margins.click();
      expect(properties.getAttribute("aria-expanded")).toBe("false");
      expect(margins.getAttribute("aria-expanded")).toBe("true");
      const marginForm = ribbonHost.querySelector<HTMLFormElement>('[data-table-form="margins"]')!;
      const left = marginForm.querySelector<HTMLInputElement>('[name="left"]')!;
      expect(Number(left.value)).toBeGreaterThan(0);
      left.value = "0.5";
      button('[data-table-more] [data-table-tool="margins"]').click();
      expect(table.cellMargin?.left).toBeCloseTo(0.5 * 96 / 2.54);
      expect(more.getAttribute("aria-expanded")).toBe("false");
      expect(row.cellMargin).toBeUndefined();
      expect(cell.margin).toBeUndefined();
      expect(workspace.history.undo()).toBe(true);
      expect(row.cellMargin).toEqual({ left: 24 });
      expect(cell.margin).toEqual({ right: 12 });
      expect(workspace.history.redo()).toBe(true);
      expect(row.cellMargin).toBeUndefined();
      expect(cell.margin).toBeUndefined();

      button("[data-table-tool=repeat-header]").click();
      expect(table.rows.map((row) => row.header)).toEqual([true, false, false]);
      more.click();
      const grid = button("[data-table-more] [data-table-tool=gridlines]");
      grid.click();
      expect(grid.getAttribute("aria-pressed")).toBe("true");

      const { default: JSZip } = await import("jszip");
      const archive = await JSZip.loadAsync(await workspace.exportDocx());
      const xml = await archive.file("word/document.xml")!.async("string");
      expect(xml).toContain("<w:tblHeader");
      expect(xml).toContain('<w:vAlign w:val="bottom"');
      expect(xml).toContain('<w:jc w:val="right"');
      workspace.history.undo();
      expect(table.rows[0].header).toBe(false);
    } finally {
      ribbon.destroy();
      workspace.dispose();
      host.remove();
      ribbonHost.remove();
      canvas.mockRestore();
    }
  });

  it("拆分普通单元格、合并保留文字，拆分表格和转换文本可撤销", () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    try {
      workspace.load(emptyDoc());
      workspace.insertTable(3, 2);
      const doc = workspace.bodyDocument()!;
      const table = doc.paragraphs.toArray().find((p) => p.table)!.table!;
      const first = table.rows[0].cells[0];
      const second = table.rows[0].cells[1];
      const select = (cell: typeof first) => {
        workspace.selection.collapse(new CaretPos({ slot: "cell", cell }, cell.document.words.head, false));
      };
      select(first);
      workspace.history.do(new InsertCommand(workspace, "甲"));
      select(second);
      workspace.history.do(new InsertCommand(workspace, "乙"));
      workspace.applyTableLayout({ type: "select", scope: "row" });
      workspace.applyTableLayout({ type: "merge" });
      expect(first.document.paragraphText()).toEqual(["甲", "乙"]);
      workspace.history.undo();
      expect(first.document.paragraphText()).toEqual(["甲"]);
      expect(second.document.paragraphText()).toEqual(["乙"]);
      workspace.history.redo();
      expect(first.document.paragraphText()).toEqual(["甲", "乙"]);
      workspace.history.undo();

      select(first);
      workspace.applyTableLayout({ type: "split-selection", rows: 2, columns: 2 });
      expect(table.rows).toHaveLength(4);
      expect(table.columnWidths).toHaveLength(3);
      expect(second.rowSpan).toBe(2);
      expect(table.rows[2].cells[0].colSpan).toBe(2);
      workspace.history.undo();
      expect(table.rows).toHaveLength(3);
      expect(table.columnWidths).toHaveLength(2);
      expect(second.rowSpan).toBe(1);

      const last = table.rows[2].cells[0];
      select(last);
      workspace.applyTableLayout({ type: "split-table" });
      let tables = doc.paragraphs.toArray().flatMap((p) => p.table ? [p.table] : []);
      expect(tables.map((t) => t.rows.length)).toEqual([2, 1]);
      expect(last.rowIndex).toBe(0);
      workspace.history.undo();
      expect(last.rowIndex).toBe(2);
      tables = doc.paragraphs.toArray().flatMap((p) => p.table ? [p.table] : []);
      expect(tables).toHaveLength(1);
      workspace.history.redo();
      expect(last.rowIndex).toBe(0);
      workspace.history.undo();

      select(first);
      workspace.applyTableLayout({ type: "convert", separator: "\t" });
      expect(doc.paragraphs.toArray().some((p) => p.isTable)).toBe(false);
      expect(doc.paragraphText()).toContain("甲\t乙");
      workspace.history.undo();
      expect(doc.paragraphs.toArray().some((p) => p.table === table)).toBe(true);
    } finally {
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });

  it("绘制和擦除分隔线修改单元格网格，文字方向和公式保存后可以继续编辑", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 900 }, clientHeight: { value: 700 } });
    scroll.getBoundingClientRect = () => DOMRect.fromRect({ width: 900, height: 700 });
    try {
      workspace.load(emptyDoc());
      workspace.insertTable(3, 2);
      const table = workspace.bodyDocument()!.paragraphs.toArray().find((p) => p.table)!.table!;
      const cell = table.rows[0].cells[0];
      const select = (target: typeof cell) => workspace.selection.collapse(new CaretPos(
        { slot: "cell", cell: target }, target.document.words.head, false,
      ));
      const pointer = (type: string, x: number, y: number) => {
        const css = workspace.viewport.worldToCss(x, y);
        scroll.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerId: 1, clientX: css.x, clientY: css.y }));
      };
      select(cell);
      const box = workspace.hitTester.cellBoxes(cell, workspace.hitContext())[0];
      const middle = box.x + box.width / 2;
      workspace.applyTableLayout({ type: "draw-table" });
      pointer("pointerdown", middle, box.y + 2);
      pointer("pointermove", middle, box.y + box.height - 2);
      pointer("pointerup", middle, box.y + box.height - 2);
      expect(table.rows[0].cells).toHaveLength(3);
      workspace.applyTableLayout({ type: "erase-table" });
      pointer("pointerdown", middle, box.y + box.height / 2);
      expect(table.rows[0].cells).toHaveLength(2);
      window.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape" }));
      expect(workspace.formatState("").tableLayout?.drawing).toBeUndefined();
      workspace.history.undo();
      expect(table.rows[0].cells).toHaveLength(3);
      workspace.history.undo();
      expect(table.rows[0].cells).toHaveLength(2);

      select(cell);
      workspace.history.do(new InsertCommand(workspace, "12"));
      select(table.rows[1].cells[0]);
      workspace.history.do(new InsertCommand(workspace, "18"));
      const total = table.rows[2].cells[0];
      select(total);
      workspace.applyTableLayout({ type: "formula", operation: "SUM", direction: "ABOVE" });
      expect(total.document.paragraphText()).toEqual(["30"]);
      expect(total.document.words.head?.data.char).toBe("30");
      workspace.history.undo();
      expect(total.document.paragraphText()).toEqual([""]);
      workspace.history.redo();

      const direction = table.rows[0].cells[1];
      select(direction);
      workspace.history.do(new InsertCommand(workspace, "竖排文字"));
      workspace.applyTableLayout({ type: "direction", vertical: true });
      expect(direction.textDirection).toBe("tbRlV");
      const ctx = workspace.hitContext();
      const { x, y, width, height } = workspace.hitTester.wordBox(
        new CaretPos({ slot: "cell", cell: direction }, direction.document.words.head, false), ctx,
      )!;
      const hit = workspace.hitTester.hit(x + width / 2, y + height / 4, ctx);
      expect(hit?.story).toEqual({ slot: "cell", cell: direction });
      expect(hit?.node?.data.char).toBe("竖");
      expect(workspace.caretWorld()?.height).toBe(1);

      const reopened = await new DocxReader().read(await workspace.exportDocx());
      const reopenedTable = reopened.paragraphs.toArray().find((p) => p.table)!.table!;
      expect(reopenedTable.rows[0].cells[1].textDirection).toBe("tbRlV");
      expect(reopenedTable.rows[2].cells[0].document.paragraphs.head?.data.blocks[0]).toMatchObject({
        text: "30", field: "FORMULA", fieldInstr: "=SUM(ABOVE)",
      });
      workspace.history.undo();
      expect(direction.textDirection).toBeUndefined();
    } finally {
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });

  it("首次输入、撤销、重做及新分支后立即刷新工具栏", () => {
    const canvas = stubCanvas2d();
    const container = document.createElement("div");
    document.body.append(container);
    const editor = createWordEditor(container);
    try {
      const ime = container.querySelector<HTMLTextAreaElement>(".ho-word-ime")!;
      const undo = container.querySelector<HTMLButtonElement>("[data-act=undo]")!;
      const redo = container.querySelector<HTMLButtonElement>("[data-act=redo]")!;
      const type = () => { ime.value = "新"; ime.dispatchEvent(new Event("input")); };
      const state = () => [!undo.disabled, !redo.disabled];
      expect(state()).toEqual([false, false]);
      type();
      expect(state()).toEqual([true, false]);
      undo.click();
      expect(state()).toEqual([false, true]);
      redo.click();
      expect(state()).toEqual([true, false]);
      undo.click();
      type();
      expect(state()).toEqual([true, false]);
    } finally {
      editor.destroy();
      container.remove();
      canvas.mockRestore();
    }
  });

  it("浮动表格切回嵌入型，撤销重做和双格式写回不重复表格", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 900 }, clientHeight: { value: 650 } });
    scroll.getBoundingClientRect = () => DOMRect.fromRect({ width: 900, height: 650 });
    try {
      workspace.load(emptyDoc());
      workspace.insertTable(3, 2);
      const model = workspace.bodyDocument()!;
      const hostPara = model.paragraphs.toArray().find(p => p.isTable)!;
      const table = hostPara.table!;
      const cell = table.rows[0].cells[0];
      workspace.selection.collapse(new CaretPos({ slot: "cell", cell }, cell.document.words.head));
      const inline = () => model.words.toArray().filter(w => w.table === table);
      workspace.applyTableLayout({ type: "select", scope: "table" });
      const word = inline()[0];
      workspace.applyTableLayout({ type: "properties", floating: true, width: 175, align: "right", gap: 12, height: 0 });
      expect(inline()).toHaveLength(0);
      expect(hostPara.hasAnchor).toBe(true);
      expect(workspace.selection.caret()?.story.slot).toBe("cell");
      expect(workspace.hitTester.cellBoxes(cell, workspace.hitContext())).toHaveLength(1);
      workspace.history.undo();
      expect(inline()[0]).toBe(word);
      workspace.history.redo();
      expect(inline()).toHaveLength(0);
      const docx = await new DocxReader().read(await workspace.exportDocx());
      const doc = (await new DocReader().read(new DocWriter().write(model))).document;
      for (const saved of [docx, doc]) {
        const tables = saved.paragraphs.toArray().filter(p => p.isTable);
        expect(tables).toHaveLength(1);
        expect(tables[0].hasAnchor).toBe(true);
        expect(tables[0].table?.anchorSet).toMatchObject({ leftAlign: "right", distLeft: 12, distRight: 12 });
      }
      workspace.applyTableLayout({ type: "properties", floating: false, height: 0 });
      expect(inline()).toHaveLength(1);
      expect(hostPara.hasAnchor).toBe(false);
      workspace.history.undo();
      expect(inline()).toHaveLength(0);
      workspace.history.redo();
      expect(inline()).toHaveLength(1);
    } finally {
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });

  it("跨页纵向合并拆分保留文字和不等宽列，DOC 与 DOCX 重开结构相同", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 900 }, clientHeight: { value: 650 } });
    scroll.getBoundingClientRect = () => DOMRect.fromRect({ width: 900, height: 650 });
    try {
      const row = (n: number) => `<w:tr><w:trPr><w:trHeight w:val="900" w:hRule="atLeast"/></w:trPr>
        <w:tc><w:p><w:r><w:t>甲${n}</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>乙${n}</w:t></w:r></w:p></w:tc></w:tr>`;
      const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body><w:tbl><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="3600"/></w:tblGrid>
        ${Array.from({ length: 10 }, (_, n) => row(n)).join("")}
        </w:tbl><w:sectPr><w:pgSz w:w="9000" w:h="5400"/>
        <w:pgMar w:top="600" w:bottom="600" w:left="900" w:right="900"/></w:sectPr></w:body></w:document>`;
      const reader = new DocxReader();
      const model = reader.readPackage(DocxPackage.fromParts({ texts: { "word/document.xml": xml } }));
      workspace.load(model);
      const table = model.paragraphs.head!.data.table!;
      const cell = table.rows[0].cells[0];
      workspace.selection.collapse(new CaretPos({ slot: "cell", cell }, cell.document.words.head));
      workspace.applyTableLayout({ type: "select", scope: "column" });
      workspace.applyTableLayout({ type: "merge" });
      const verify = async (span: number) => {
        expect(cell.rowSpan).toBe(span);
        const docx = await reader.read(await workspace.exportDocx());
        const doc = (await new DocReader().read(new DocWriter().write(model))).document;
        for (const saved of [docx, doc]) {
          const t = saved.paragraphs.head!.data.table!;
          expect(t.rows).toHaveLength(10);
          expect(t.columns.map(c => c.width)).toEqual([120, 240]);
          expect(t.rows[0].cells[0].rowSpan).toBe(span);
          expect(t.rows.flatMap(r => r.cells.flatMap(c => c.document.paragraphText())).join("").match(/甲[0-9]/g))
            .toEqual(Array.from({length:10}, (_, i) => "甲" + i));
        }
      };
      await verify(10);
      expect(workspace.hitTester.cellBoxes(cell, workspace.hitContext()).length).toBeGreaterThan(1);
      workspace.applyTableLayout({ type: "split-selection", rows: 10, columns: 1 });
      await verify(1);
      workspace.history.undo();
      expect(cell.rowSpan).toBe(10);
      workspace.history.redo();
      expect(cell.rowSpan).toBe(1);
    } finally {
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });

  it("续页第二行表头输入、撤销、重做保留光标所在页，保存只写一次", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 900 }, clientHeight: { value: 650 } });
    scroll.getBoundingClientRect = () => DOMRect.fromRect({ width: 900, height: 650 });
    try {
      const row = (label: string, header = false) => `<w:tr><w:trPr>${header ? "<w:tblHeader/>" : ""}
        <w:cantSplit/><w:trHeight w:val="750" w:hRule="exact"/></w:trPr>
        <w:tc><w:p><w:r><w:t>${label}</w:t></w:r></w:p></w:tc></w:tr>`;
      const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body><w:tbl><w:tblGrid><w:gridCol w:w="4800"/></w:tblGrid>
        ${row("汇总", true)}${row("项目", true)}${row("明细").repeat(9)}
        </w:tbl><w:sectPr><w:pgSz w:w="9000" w:h="5400"/>
        <w:pgMar w:top="600" w:bottom="600" w:left="900" w:right="900"/></w:sectPr></w:body></w:document>`;
      const reader = new DocxReader();
      const model = reader.readPackage(DocxPackage.fromParts({ texts: { "word/document.xml": xml } }));
      workspace.load(model);
      const table = model.paragraphs.head!.data.table!;
      const cell = table.rows[1].cells[0];
      const hit = workspace.hitTester;
      const boxes = hit.cellBoxes(cell, workspace.hitContext());
      expect(boxes.length).toBeGreaterThanOrEqual(3);
      const target = boxes[2];
      const pos = hit.hit(target.x + 8, target.y + 10, workspace.hitContext())!;
      expect(pos.node?.data.char).toBe("项");
      workspace.selection.collapse(pos);
      const check = () => {
        const caret = hit.caretBox(workspace.selection.caret()!, workspace.hitContext())!;
        expect(caret.y).toBeGreaterThanOrEqual(target.y);
        expect(caret.y).toBeLessThan(target.y + target.height);
      };
      check();
      workspace.history.do(new InsertCommand(workspace, "新"));
      check();
      workspace.history.undo();
      check();
      workspace.history.redo();
      check();
      const docx = await reader.read(await workspace.exportDocx());
      const doc = (await new DocReader().read(new DocWriter().write(model))).document;
      for (const saved of [docx, doc]) {
        const rows = saved.paragraphs.toArray().find(p => p.table)!.table!.rows;
        expect(rows).toHaveLength(11);
        expect(rows.filter(r => r.header)).toHaveLength(2);
        expect(rows[1].cells[0].document.paragraphText().join("")).toBe("新项目");
      }
    } finally {
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });

  it("固定居中表超出正文边界后仍可点击首片和续页，并保存原有行规则", async () => {
    const canvas = stubCanvas2d();
    const host = document.createElement("div");
    document.body.append(host);
    const workspace = new Workspace(host);
    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperties(scroll, { clientWidth: { value: 900 }, clientHeight: { value: 650 } });
    scroll.getBoundingClientRect = () => DOMRect.fromRect({ width: 900, height: 650 });
    try {
      const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body><w:tbl>
          <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/></w:tblPr>
          <w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="4800"/></w:tblGrid>
          <w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="800" w:hRule="exact"/></w:trPr>
            <w:tc><w:p><w:r><w:t>标题</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>内容</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p><w:r><w:t>名称</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:pPr><w:spacing w:line="560" w:lineRule="exact"/></w:pPr>
              <w:r><w:t>第一行</w:t></w:r>${"<w:r><w:br/></w:r><w:r><w:t>续行</w:t></w:r>".repeat(7)}
            </w:p></w:tc>
          </w:tr>
        </w:tbl><w:sectPr><w:pgSz w:w="9000" w:h="5400"/>
          <w:pgMar w:top="600" w:bottom="705" w:left="1800" w:right="1800"/>
        </w:sectPr></w:body></w:document>`;
      const reader = new DocxReader();
      const doc = reader.readPackage(DocxPackage.fromParts({ texts: { "word/document.xml": xml } }));
      workspace.load(doc);
      const table = doc.paragraphs.head!.data.table!;
      const [label, text] = table.rows[1].cells;
      const hit = workspace.hitTester;
      const context = workspace.hitContext();
      const { origins, pageSetup } = context;
      const bodyLines = context.body?.lines;
      expect(origins.length).toBeGreaterThan(1);
      const box = hit.cellBoxes(label, context)[0];
      const bodyLeft = origins[0].x + pageSetup.contentLeft();
      const bottom = box.visibleY! + box.visibleHeight!;
      const labelBox = hit.wordBox(new CaretPos({ slot: "cell", cell: label }, label.document.words.head, false), context)!;
      expect(box.x).toBeCloseTo(bodyLeft - 40);
      expect(table.columnWidths.reduce((sum, width) => sum + width, 0)).toBeCloseTo(440);
      expect(pageSetup.leftMargin).toBe(120);
      expect(origins[0].y + pageSetup.contentBottom() - bottom).toBeGreaterThan(5);
      expect(labelBox.y + labelBox.height / 2).toBeCloseTo(box.visibleY! + box.visibleHeight! / 2, 0);

      const edit = (cell: typeof label, x: number, y: number, chars: string) => {
        const pointer = workspace.viewport.worldToCss(x, y);
        const caret = workspace.hitClient(pointer.x, pointer.y);
        expect(caret?.story).toEqual({ slot: "cell", cell });
        workspace.selection.collapse(caret!);
        workspace.history.do(new InsertCommand(workspace, chars));
      };
      edit(label, bodyLeft - 12, labelBox.y + labelBox.height / 2, "首片");
      const editedContext = workspace.hitContext();
      expect(editedContext.body?.lines).toBe(bodyLines);
      expect(editedContext.origins.length).toBeGreaterThan(1);
      const next = hit.cellBoxes(text, editedContext).find((part) => part.visibleY! >= editedContext.origins[1].y);
      expect(next).toBeDefined();
      edit(text, next!.x + 10, next!.visibleY! + 15, "续页");

      const saved = await reader.read(await workspace.exportDocx());
      const reopened = saved.paragraphs.head!.data.table!;
      expect(reopened.layout).toBe("fixed");
      expect(reopened.width).toEqual({ type: "auto", value: 0 });
      expect(reopened.rows[0]).toMatchObject({ heightRule: "exact", keepOnPage: true });
      expect(reopened.rows[1].cells[0].document.paragraphText().join("")).toContain("首片");
      expect(reopened.rows[1].cells[1].document.paragraphText().join("")).toContain("续页");
    } finally {
      workspace.dispose();
      host.remove();
      canvas.mockRestore();
    }
  });

  it("点击和右键表格左上角控点后，工具栏与右键菜单均可操作整张表", () => {
    const spy = stubCanvas2d();
    const host = document.createElement("div");
    const ribbonHost = document.createElement("div");
    Object.defineProperty(host, "clientWidth", { value: 900, configurable: true });
    Object.defineProperty(host, "clientHeight", { value: 700, configurable: true });
    document.body.append(ribbonHost, host);

    const workspace = new Workspace(host);
    workspace.load(emptyDoc());
    workspace.insertTable(2, 2);
    const ribbon = new Ribbon(ribbonHost, {
      formatState: () => workspace.formatState(""),
    } as RibbonHost);
    const detachRibbon = workspace.onUi((revealTableLayout) => ribbon.sync(revealTableLayout));
    const tablePanel = ribbonHost.querySelector<HTMLElement>("[data-page=table]")!;

    const doc = workspace.bodyDocument()!;
    const tablePara = doc.paragraphs.toArray().find((item) => item.isTable)!;
    const table = tablePara.table!;
    expect(table.rows).toHaveLength(2);

    const scroll = host.querySelector<HTMLElement>(".ho-word-scroll")!;
    Object.defineProperty(scroll, "clientWidth", { value: 900, configurable: true });
    Object.defineProperty(scroll, "clientHeight", { value: 700, configurable: true });
    scroll.getBoundingClientRect = () =>
      ({ left: 0, top: 0, right: 900, bottom: 700, width: 900, height: 700, x: 0, y: 0, toJSON: () => ({}) }) as DOMRect;

    const handles = (workspace as unknown as { hit: { tableHandles: (ctx: unknown) => { x: number; y: number; size: number }[] }; hitContext: () => unknown })
      .hit.tableHandles((workspace as unknown as { hitContext: () => unknown }).hitContext());
    expect(handles).toHaveLength(1);
    const handle = handles[0];
    const vp = (workspace as unknown as { viewport: { worldToCss: (x: number, y: number) => { x: number; y: number } } }).viewport;
    const handleCss = vp.worldToCss(handle.x + handle.size / 2, handle.y + handle.size / 2);
    const clientX = handleCss.x;
    const clientY = handleCss.y;

    const clickHandle = () => {
      scroll.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0, clientX, clientY, pointerId: 1 }));
      scroll.dispatchEvent(new PointerEvent("pointerup", { bubbles: true, button: 0, clientX, clientY, pointerId: 1 }));
    };
    expect(tablePanel.hidden).toBe(true);
    clickHandle();
    expect(tablePanel.hidden).toBe(false);
    expect(workspace.selection.flow).not.toBeNull();
    expect(workspace.formatState("").inTable).toBe(true);
    expect(workspace.tableMenuState()).toEqual({
      canMerge: true,
      canSplit: false,
      canDeleteRow: true,
      canDeleteCol: true,
    });
    expect(ribbonHost.querySelector<HTMLButtonElement>("[data-table-tool=merge]")?.disabled).toBe(false);

    ribbonHost.querySelector<HTMLButtonElement>("[data-tab=home]")!.click();
    workspace.onSelectionChange();
    expect(tablePanel.hidden).toBe(true);
    clickHandle();
    expect(tablePanel.hidden).toBe(false);

    // 右键点表格左上角控点：保持整表选中并弹出表格右键菜单
    scroll.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX, clientY }));
    const menu = host.querySelector<HTMLElement>(".ho-word-contextmenu")!;
    expect(menu.hidden).toBe(false);
    const mergeBtn = [...menu.querySelectorAll("button")].find((btn) => btn.dataset.act === "mergeCells")!;
    expect(mergeBtn.disabled).toBe(false);
    mergeBtn.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    expect(table.rows[0].cells).toHaveLength(1);
    expect(table.rows[0].cells[0].rowSpan).toBe(2);
    expect(table.rows[0].cells[0].colSpan).toBe(2);

    // 整表选区仍保留：此时可以拆回 2x2
    expect(workspace.tableMenuState()?.canSplit).toBe(true);
    workspace.splitTableCell();
    expect(table.rows[0].cells).toHaveLength(2);
    expect(table.rows[1].cells).toHaveLength(2);

    // 整表选区下应用边框
    workspace.applyTableBorder("none");
    expect(table.rows[0].cells[0].borders?.top?.type).toBe("nil");

    // 右键点单元格内部时仍保留整表选区，并可通过“删除表格”删掉整张表及撤销恢复
    const box = (workspace as unknown as { hit: { cellBoxes: (cell: unknown, ctx: unknown) => { x: number; y: number }[] }; hitContext: () => unknown })
      .hit.cellBoxes(table.rows[0].cells[1], (workspace as unknown as { hitContext: () => unknown }).hitContext())[0];
    const cellCss = vp.worldToCss(box.x + 8, box.y + 8);
    scroll.dispatchEvent(
      new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: cellCss.x, clientY: cellCss.y }),
    );
    expect(workspace.tableMenuState()?.canMerge).toBe(true);
    const delTableBtn = [...menu.querySelectorAll("button")].find((btn) => btn.dataset.act === "deleteTable")!;
    delTableBtn.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    expect(doc.paragraphs.toArray().some((item) => item.isTable)).toBe(false);
    expect(tablePanel.hidden).toBe(true);

    workspace.history.undo();
    expect(doc.paragraphs.toArray().some((item) => item.isTable)).toBe(true);

    detachRibbon();
    ribbon.destroy();
    ribbonHost.remove();
    workspace.dispose();
    host.remove();
    spy.mockRestore();
  });

  it("表格内按 Tab 切换到下一个单元格，末格按 Tab 自动追加新行", () => {
    const spy = stubCanvas2d();
    const host = document.createElement("div");
    Object.defineProperty(host, "clientWidth", { value: 900, configurable: true });
    Object.defineProperty(host, "clientHeight", { value: 700, configurable: true });
    document.body.appendChild(host);

    const workspace = new Workspace(host);
    workspace.load(emptyDoc());
    workspace.insertTable(2, 2);

    const doc = workspace.bodyDocument()!;
    const table = doc.paragraphs.toArray().find((item) => item.isTable)!.table!;
    const ime = host.querySelector<HTMLTextAreaElement>(".ho-word-ime")!;
    expect(workspace.selection.caret()?.story).toEqual({ slot: "cell", cell: table.rows[0].cells[0] });

    const tab = (shiftKey = false) =>
      ime.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", shiftKey, bubbles: true, cancelable: true }));

    tab();
    expect(workspace.selection.caret()?.story).toEqual({ slot: "cell", cell: table.rows[0].cells[1] });
    tab();
    expect(workspace.selection.caret()?.story).toEqual({ slot: "cell", cell: table.rows[1].cells[0] });
    tab(true);
    expect(workspace.selection.caret()?.story).toEqual({ slot: "cell", cell: table.rows[0].cells[1] });
    tab();
    tab();
    expect(workspace.selection.caret()?.story).toEqual({ slot: "cell", cell: table.rows[1].cells[1] });
    tab();
    expect(table.rows).toHaveLength(3);
    expect(workspace.selection.caret()?.story).toEqual({ slot: "cell", cell: table.rows[2].cells[0] });

    workspace.dispose();
    host.remove();
    spy.mockRestore();
  });
});
