import { afterEach, describe, expect, it, vi } from "vitest";
import { WebSave } from "../../src/app/WebSave";
import { History } from "../../src/edit/History";
import { setLocale } from "../../src/ui/locale";

const command = { do() {}, undo() {} };

function setup() {
  const app = document.createElement("div");
  app.innerHTML = '<button data-act="save"><svg></svg></button><span class="ho-word-statusbar-count"></span>';
  document.body.append(app);
  const history = new History();
  const lifecycle = new AbortController();
  let tracking = false;
  const save = new WebSave(app, () => history.position + "/" + tracking, lifecycle.signal);
  save.reset("doc");
  return {
    app, history, save, lifecycle,
    track(value: boolean) { tracking = value; save.sync(); },
    click(choice: string) { app.querySelector<HTMLButtonElement>('[data-choice="' + choice + '"]')!.click(); },
    leave() { return window.dispatchEvent(new Event("beforeunload", { cancelable: true })); },
  };
}

afterEach(() => {
  document.body.replaceChildren();
  setLocale("zh-CN");
});

describe("standalone web save protection", () => {
  it("keeps the save icon when switching document formats", () => {
    const { app, save, lifecycle } = setup();
    const button = app.querySelector("button")!;
    expect(button.getAttribute("aria-label")).toBe("保存 DOC");
    save.reset("docx");
    expect(button.getAttribute("aria-label")).toBe("保存 DOCX");
    expect(button.querySelector("svg")).not.toBeNull();
    expect(button.textContent).toBe("");
    lifecycle.abort();
  });

  it("restores checkpoints on undo and redo but distinguishes branches and revision settings", () => {
    const { history, save, track, lifecycle, leave } = setup();
    history.do(command);
    save.sync();
    expect(leave()).toBe(false);
    save.begin("doc");
    save.downloaded(save.position());
    expect(leave()).toBe(true);
    track(true);
    expect(save.changed).toBe(true);
    track(false);
    expect(save.changed).toBe(false);
    history.undo();
    expect(save.changed).toBe(true);
    history.redo();
    expect(save.changed).toBe(false);
    history.undo();
    history.do(command);
    save.sync();
    expect(save.changed).toBe(true);
    expect(leave()).toBe(false);
    lifecycle.abort();
    expect(leave()).toBe(true);
  });

  it("retains newer edits and leaves the DOC checkpoint alone on DOCX export or failure", () => {
    const { history, save, lifecycle, app } = setup();
    history.do(command);
    const exported = save.position();
    save.begin("doc");
    history.do(command);
    save.downloaded(exported);
    expect(save.changed).toBe(true);
    save.begin("docx");
    save.downloaded(save.position());
    expect(app.textContent).toContain("已发起 DOCX 下载");
    expect(save.changed).toBe(true);
    save.begin("doc");
    save.failed();
    expect(app.textContent).toContain("保存失败");
    expect(save.changed).toBe(true);
    history.undo();
    expect(save.changed).toBe(false);
    lifecycle.abort();
  });

  it("keeps the current document on cancellation or save failure", async () => {
    const { history, save, click, lifecycle } = setup();
    const write = vi.fn(async () => false);
    history.do(command);
    for (const choice of ["cancel", "save", "discard"]) {
      const pending = save.allowReplace("A.doc", false, write);
      click(choice);
      expect(await pending).toBe(choice === "discard");
    }
    expect(write).toHaveBeenCalledTimes(1);
    expect(save.changed).toBe(true);
    lifecycle.abort();
  });

  it("offers a localized DOCX alternative before a lossy download", async () => {
    const { app, save, click, lifecycle } = setup();
    setLocale("en");
    const pending = save.confirmLoss(["embedded objects"]);
    expect(app.textContent).toContain("embedded objects");
    expect(app.textContent).toContain("Save As DOCX");
    click("docx");
    expect(await pending).toBe("docx");
    lifecycle.abort();
  });
});
