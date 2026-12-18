import { currentLocale, t } from "../ui/locale";
import type { WordFileFormat } from "./createWordEditor";

type Choice = "cancel" | "discard" | "save" | "docx";
type Action = [Choice, string];

/** Standalone editor only. An embedded editor's host manages its own save lifecycle. */
export class WebSave {
  private readonly label = document.createElement("span");
  private saved: string;
  private bound = false;
  private phase: "idle" | "saving" | "download" | "written" | "failed" = "idle";
  private format: WordFileFormat = "docx";
  private target: WordFileFormat = "docx";
  private lastPosition: string;
  private listening = false;
  private dialog?: HTMLDialogElement;

  constructor(
    private app: HTMLElement,
    readonly position: () => string,
    private signal: AbortSignal,
  ) {
    this.saved = this.lastPosition = position();
    this.label.className = "ho-word-save-status";
    this.label.setAttribute("role", "status");
    signal.addEventListener("abort", () => this.dialog?.close(), { once: true });
  }

  get changed(): boolean {
    return this.saved !== this.position();
  }

  get prompting(): boolean {
    return !!this.dialog;
  }

  private readonly beforeLeave = (event: BeforeUnloadEvent) => {
    if (!this.changed) return;
    event.preventDefault();
    event.returnValue = true;
  };

  reset(format: WordFileFormat, restored = false, bound = false): void {
    this.bound = bound;
    this.format = format;
    this.saved = restored ? "" : this.position();
    this.phase = "idle";
    this.sync();
  }

  begin(target: WordFileFormat): void {
    this.target = target;
    this.phase = "saving";
    this.sync();
  }

  downloaded(position: string): void {
    if (this.format === this.target) this.saved = position;
    this.phase = "download";
    this.sync();
  }

  written(position: string): void {
    this.saved = position;
    this.phase = "written";
    this.sync();
  }

  async confirmOverwrite(name: string): Promise<boolean> {
    return await this.ask(t("确认写回原文件"),
      t("将替换磁盘上的“{name}”。复杂内容可能简化，建议先备份。", { name }),
      [["cancel", t("取消")], ["save", t("确认覆盖")]]) === "save";
  }

  finish(): void {
    if (this.phase === "saving") {
      this.phase = "idle";
      this.sync();
    }
  }

  failed(): void {
    this.phase = "failed";
    this.sync();
  }

  sync(): void {
    if (this.signal.aborted) return;
    if (this.lastPosition !== this.position() && this.phase !== "saving") this.phase = "idle";
    this.lastPosition = this.position();
    const dirty = this.changed;
    if (dirty !== this.listening) {
      this.listening = dirty;
      if (dirty) window.addEventListener("beforeunload", this.beforeLeave, { signal: this.signal });
      else window.removeEventListener("beforeunload", this.beforeLeave);
    }
    const write = this.app.querySelector<HTMLButtonElement>('[data-act="write-original"]');
    if (write) write.hidden = !this.bound;
    const button = this.app.querySelector<HTMLButtonElement>('[data-act="save"]');
    const format = this.format.toUpperCase();
    if (button) {
      button.title = t("下载 {format} 副本", { format });
      const label = t("保存") + " " + format;
      if (button.getAttribute("aria-label") !== label) button.setAttribute("aria-label", label);
    }
    if (!this.label.isConnected) this.app.querySelector(".ho-word-statusbar-count")?.after(this.label);
    const parts = [format];
    if (dirty) parts.push(t("未保存"));
    if (this.phase === "saving") parts.push(t("正在生成…"));
    if (this.phase === "failed") parts.push(t("保存失败"));
    if (this.phase === "written") parts.push(t("已写回原文件"));
    if (this.phase === "download") parts.push(t("已发起 {format} 下载", { format: this.target.toUpperCase() }));
    this.label.dataset.dirty = String(dirty);
    this.label.title = this.label.textContent = parts.join(" · ");
  }

  async allowReplace(name: string, readOnly: boolean, save: () => Promise<boolean>): Promise<boolean> {
    if (this.prompting || this.phase === "saving") return false;
    if (!this.changed) return true;
    const actions: Action[] = [["cancel", t("取消")], ["discard", t("放弃修改")]];
    if (!readOnly) actions.push(["save", t("保存副本")]);
    const message = readOnly ? t("请返回编辑模式保存副本，或放弃修改。")
      : t("要先下载“{name}”的副本吗？原文件不会被覆盖。", { name });
    const choice = await this.ask(t("有未保存的修改"), message, actions);
    if (choice === "discard") return true;
    return choice === "save" && await save() && !this.changed;
  }

  confirmLoss(warnings: readonly string[]): Promise<Choice> {
    return this.ask(t("确认保存为 DOC"),
      t("保存为 DOC 时，{warnings}可能丢失或简化。请保留原件。", { warnings: warnings.join(currentLocale() === "en" ? ", " : "、") }),
      [["cancel", t("取消")], ["docx", t("另存为") + " DOCX"], ["save", t("继续下载 DOC")]]);
  }

  private ask(title: string, message: string, actions: Action[]): Promise<Choice> {
    const dialog = document.createElement("dialog");
    this.dialog = dialog;
    dialog.className = "ho-word-save-dialog";
    dialog.setAttribute("aria-label", title);
    const heading = document.createElement("h2");
    heading.textContent = title;
    const detail = document.createElement("p");
    detail.id = "ho-word-save-detail";
    dialog.setAttribute("aria-describedby", detail.id);
    detail.textContent = message;
    const buttons = document.createElement("div");
    for (const [choice, label] of actions) {
      const button = document.createElement("button");
      button.type = "button";
      button.dataset.choice = choice;
      button.textContent = label;
      button.onclick = () => dialog.close(choice);
      buttons.append(button);
    }
    dialog.append(heading, detail, buttons);
    this.app.append(dialog);
    return new Promise(resolve => {
      dialog.addEventListener("close", () => {
        this.dialog = undefined;
        dialog.remove();
        resolve((dialog.returnValue || "cancel") as Choice);
      }, { once: true });
      dialog.showModal();
    });
  }
}
