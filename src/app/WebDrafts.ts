import { currentLocale, t } from "../ui/locale";
import { DraftStore, draftPreference, type Draft } from "./DraftStore";

interface DraftHost {
  name(): string;
  changed(): boolean;
  snapshot(): Promise<ArrayBuffer>;
  restore(name: string, file: Blob): Promise<void>;
}

function uniqueId(): string {
  return Array.from(crypto.getRandomValues(new Uint32Array(4))).join("-");
}

export class WebDrafts {
  private readonly button = document.createElement("button");
  private readonly store = new DraftStore();
  private token: string | null = null;
  private id = "";
  private revision = 0;
  private timer?: number;
  private firstEdit?: number;
  private savedAt?: number;
  private refreshList?: () => Promise<void>;
  private available = 0;
  private failed = false;
  private pending = false;
  private writing = false;
  private dialog?: HTMLDialogElement;

  constructor(private app: HTMLElement, private host: DraftHost, private signal: AbortSignal) {
    this.button.type = "button";
    this.button.className = "ho-word-drafts";
    this.button.onclick = () => void this.open();
    this.readSetting();
    window.addEventListener("storage", event => {
      if (event.key !== draftPreference && event.key !== null) return;
      this.dialog?.close();
      this.readSetting();
    }, { signal });
    signal.addEventListener("abort", () => {
      this.reset();
      this.dialog?.close();
    }, { once: true });
  }

  private readSetting(): void {
    this.reset();
    try {
      this.token = window.localStorage.getItem(draftPreference);
    } catch {
      this.token = null;
    }
    this.sync();
    const token = this.token;
    if (token) {
      void this.store.count().then(count => {
        if (this.token !== token) return;
        this.available = count;
        this.sync();
      }).catch(() => {
        if (this.token !== token) return;
        this.failed = true;
        this.sync();
      });
    }
  }

  reset(): void {
    clearTimeout(this.timer);
    this.revision++;
    this.firstEdit = this.savedAt = undefined;
    this.id = "";
    this.pending = this.failed = false;
    this.sync();
  }

  sync(): void {
    if (this.signal.aborted) return;
    if (!this.button.isConnected) this.app.querySelector(".ho-word-statusbar-zoom")?.before(this.button);
    this.button.textContent = this.status();
    this.button.title = t("本地草稿");
    this.button.dataset.failed = String(this.failed);
  }

  private status(): string {
    if (this.failed) return t("草稿保存失败");
    if (!this.token) return t("本地草稿");
    if (this.pending) return t("草稿待保存");
    if (this.savedAt) {
      const time = new Date(this.savedAt).toLocaleTimeString(currentLocale(), {
        hour: "2-digit", minute: "2-digit", second: "2-digit",
      });
      return t("草稿 {time}", { time });
    }
    return this.available ? t("本地草稿 ({count})", { count: this.available }) : t("草稿已开启");
  }

  queueChange(): void {
    const revision = this.revision;
    queueMicrotask(() => {
      // Loading a document resets the session after its content event.
      if (revision === this.revision) this.change();
    });
  }

  private change(): void {
    if (!this.token || this.signal.aborted) return;
    clearTimeout(this.timer);
    this.revision++;
    this.failed = false;
    this.pending = this.host.changed();
    this.sync();
    if (!this.pending) {
      this.firstEdit = undefined;
      return;
    }
    this.firstEdit ??= Date.now();
    const wait = Math.max(0, Math.min(2000, this.firstEdit + 15000 - Date.now()));
    this.timer = window.setTimeout(() => void this.flush(), wait);
  }

  private async flush(): Promise<void> {
    if (!this.pending || !this.token || this.writing) return;
    this.writing = true;
    this.firstEdit = undefined;
    const revision = this.revision;
    const token = this.token;
    try {
      const name = this.host.name();
      const data = await this.host.snapshot();
      if (this.signal.aborted || revision !== this.revision) return;
      const time = Date.now();
      const creating = !this.id;
      this.id ||= uniqueId();
      await this.store.write({ id: this.id, name, time, file: new Blob([data]) }, token);
      if (creating && token === this.token) this.available++;
      if (revision === this.revision) {
        this.savedAt = time;
        void this.refreshList?.();
      }
    } catch {
      if (revision === this.revision) this.failed = true;
    } finally {
      this.writing = false;
      if (revision === this.revision) this.pending = false;
      else if (this.pending) this.change();
      this.sync();
    }
  }

  private async open(): Promise<void> {
    if (this.dialog) return;
    const dialog = document.createElement("dialog");
    this.dialog = dialog;
    dialog.className = "ho-word-save-dialog ho-word-draft-dialog";
    dialog.setAttribute("aria-label", t("本地草稿"));
    dialog.innerHTML = `
      <h2>${t("本地草稿")}</h2>
      <p>${t("开启后，暂停输入约 2 秒会将副本存入此浏览器。共享设备上的其他使用者可能看到草稿。复杂内容可能简化，请另行下载正式文件。")}</p>
      <label><input type="checkbox"> ${t("自动保存本地草稿")}</label>
      <ul></ul>
      <p role="status"></p>
      <div><button type="button" data-clear>${t("关闭并清除全部草稿")}</button>
      <button type="button" data-close>${t("关闭")}</button></div>`;
    const toggle = dialog.querySelector("input")!;
    const list = dialog.querySelector("ul")!;
    const status = dialog.querySelector<HTMLElement>('[role="status"]')!;
    const clear = dialog.querySelector<HTMLButtonElement>("[data-clear]")!;
    const error = () => { status.textContent = t("无法访问本地草稿，请检查浏览器存储权限和可用空间。"); };
    const refresh = async () => {
      toggle.checked = !!this.token;
      try {
        const rows = await this.store.list();
        if (this.dialog !== dialog) return;
        this.available = rows.length;
        this.sync();
        list.replaceChildren(...rows.map(row => this.row(row, dialog, refresh, error)));
        status.textContent = rows.length ? "" : t("暂无草稿");
        clear.disabled = !rows.length && !this.token;
      } catch { error(); }
    };
    this.refreshList = refresh;
    toggle.onchange = () => {
      try {
        if (toggle.checked) window.localStorage.setItem(draftPreference, uniqueId());
        else window.localStorage.removeItem(draftPreference);
        this.readSetting();
        this.change();
        void refresh();
      } catch { toggle.checked = !!this.token; error(); }
    };
    clear.onclick = async () => {
      if (!window.confirm(t("关闭自动保存并删除此浏览器中的全部草稿？此操作无法撤销。"))) return;
      try {
        window.localStorage.removeItem(draftPreference);
        this.readSetting();
        toggle.checked = false;
        await this.store.remove();
        await refresh();
      } catch { error(); }
    };
    dialog.querySelector<HTMLButtonElement>("[data-close]")!.onclick = () => dialog.close();
    dialog.onclose = () => { dialog.remove(); this.dialog = undefined; this.refreshList = undefined; };
    this.app.append(dialog);
    dialog.showModal();
    await refresh();
  }

  private row(draft: Draft, dialog: HTMLDialogElement, refresh: () => Promise<void>, error: () => void): HTMLLIElement {
    const row = document.createElement("li");
    const info = document.createElement("span");
    info.textContent = draft.name;
    const date = document.createElement("small");
    date.textContent = new Date(draft.time).toLocaleString(currentLocale());
    info.append(date);
    const restore = document.createElement("button");
    restore.textContent = t("恢复为副本");
    restore.onclick = () => {
      dialog.close();
      const name = draft.name.replace(/(\.docx?)$/i, " - " + t("恢复副本") + "$1");
      void this.host.restore(name, draft.file);
    };
    const remove = document.createElement("button");
    remove.textContent = t("删除");
    remove.onclick = async () => {
      if (!window.confirm(t("删除草稿“{name}”？", { name: draft.name }))) return;
      try {
        if (this.id === draft.id) this.reset();
        await this.store.remove(draft.id);
        await refresh();
      } catch { error(); }
    };
    row.append(info, restore, remove);
    return row;
  }
}
