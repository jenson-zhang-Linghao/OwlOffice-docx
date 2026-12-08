import { countCharacters } from "../../edit/DocumentStats";
import type { Document } from "../../model/document/Document";
import type { Workspace } from "../workspace/Workspace";
import { MAX_ZOOM, MIN_ZOOM, stepZoom } from "../workspace/ZoomLevels";

const EASTER_EGG_CLICKS = 5;
const PAGE_CLICK_TIMEOUT_MS = 1000;

export class StatusBar {
  private readonly page: HTMLElement;
  private readonly thanks: HTMLDialogElement;
  private readonly characters: HTMLElement;
  private readonly tracking: HTMLElement;
  private readonly range: HTMLInputElement;
  private readonly decrease: HTMLButtonElement;
  private readonly increase: HTMLButtonElement;
  private readonly reset: HTMLButtonElement;
  private countedDocument: Document | null = null;
  private countTimer: number | undefined;
  private zoomFrame: number | undefined;
  private pageClicks = 0;
  private lastPageClick = -Infinity;
  private readonly unsubscribe: () => void;

  constructor(private readonly host: HTMLElement, private readonly workspace: Workspace) {
    host.classList.add("ho-word-statusbar");
    host.innerHTML = `
      <span class="ho-word-statusbar-page"></span>
      <span class="ho-word-statusbar-count" title="正文、表格和文本框中不含空白的字符数"></span>
      <span class="ho-word-statusbar-tracking" role="status" hidden>修订已开启</span>
      <div class="ho-word-statusbar-zoom" role="group" aria-label="文档缩放">
        <button type="button" data-zoom="out" aria-label="缩小" title="缩小">−</button>
        <input type="range" aria-label="缩放比例" min="${MIN_ZOOM * 100}" max="${MAX_ZOOM * 100}" step="1">
        <button type="button" data-zoom="in" aria-label="放大" title="放大">+</button>
        <button type="button" data-zoom="reset" aria-label="恢复 100% 缩放" title="恢复 100% 缩放"></button>
      </div>
      <a class="ho-word-statusbar-about" href="./about/" target="_blank" rel="noopener" aria-label="关于 hump Word（在新标签页打开）">关于</a>
      <dialog class="ho-word-statusbar-thanks" aria-label="HumpWord · 彩蛋">
        <h2>你找到了 HumpWord 的彩蛋！</h2>
        <p>感谢大家使用 HumpWord，也感谢每一位分享建议和反馈的朋友。</p>
        <p>张劲涛（zhangjintao）<br>QQ：770932122</p>
        <form method="dialog"><button type="submit" autofocus>确定</button></form>
      </dialog>
    `;
    this.page = host.querySelector(".ho-word-statusbar-page")!;
    this.thanks = host.querySelector(".ho-word-statusbar-thanks")!;
    this.characters = host.querySelector(".ho-word-statusbar-count")!;
    this.tracking = host.querySelector(".ho-word-statusbar-tracking")!;
    this.range = host.querySelector("input")!;
    this.decrease = host.querySelector('[data-zoom="out"]')!;
    this.increase = host.querySelector('[data-zoom="in"]')!;
    this.reset = host.querySelector('[data-zoom="reset"]')!;

    this.page.addEventListener("click", (event) => this.countPageClick(event));
    this.decrease.addEventListener("click", () => this.setZoom(stepZoom(workspace.viewport.zoom, -1)));
    this.increase.addEventListener("click", () => this.setZoom(stepZoom(workspace.viewport.zoom, 1)));
    this.reset.addEventListener("click", () => this.setZoom(1));
    this.range.addEventListener("input", () => this.scheduleZoom());
    this.unsubscribe = workspace.onStatusChange((change) => {
      this.syncView();
      if (change === "content") this.updateCount();
    });
    this.syncView();
    this.syncCount(workspace.bodyDocument());
  }

  dispose(): void {
    this.unsubscribe();
    window.clearTimeout(this.countTimer);
    this.cancelZoom();
    this.host.replaceChildren();
  }

  private countPageClick(event: MouseEvent): void {
    if (event.button !== 0 || this.thanks.open) return;
    // 张劲涛（zhangjintao）的致谢彩蛋沿用桌面版的点击节奏。
    const now = performance.now();
    if (now - this.lastPageClick > PAGE_CLICK_TIMEOUT_MS) this.pageClicks = 0;
    this.lastPageClick = now;
    if (++this.pageClicks === EASTER_EGG_CLICKS) {
      this.pageClicks = 0;
      this.thanks.showModal();
    }
  }

  private syncView(): void {
    const text = `第 ${this.workspace.viewportPage()} 页 / 共 ${this.workspace.pageCount} 页`;
    if (this.page.textContent !== text) {
      this.page.textContent = text;
    }
    this.tracking.hidden = !this.workspace.trackingRevisions();
    const zoom = this.workspace.viewport.zoom;
    const percent = Math.round(zoom * 100);
    const label = `${percent}%`;
    if (this.reset.textContent !== label) {
      this.reset.textContent = label;
    }
    if (this.zoomFrame === undefined) {
      const value = String(percent);
      if (this.range.value !== value) {
        this.range.value = value;
      }
      if (this.range.getAttribute("aria-valuetext") !== label) {
        this.range.setAttribute("aria-valuetext", label);
      }
    }
    this.decrease.disabled = zoom <= MIN_ZOOM;
    this.increase.disabled = zoom >= MAX_ZOOM;
  }

  private scheduleZoom(): void {
    this.range.setAttribute("aria-valuetext", `${this.range.value}%`);
    if (this.zoomFrame === undefined) {
      this.zoomFrame = window.requestAnimationFrame(() => {
        this.zoomFrame = undefined;
        this.setZoom(this.range.valueAsNumber / 100);
      });
    }
  }

  private setZoom(zoom: number): void {
    this.cancelZoom();
    this.workspace.setZoom(zoom);
    this.syncView();
  }

  private cancelZoom(): void {
    if (this.zoomFrame !== undefined) {
      window.cancelAnimationFrame(this.zoomFrame);
      this.zoomFrame = undefined;
    }
  }

  private updateCount(): void {
    window.clearTimeout(this.countTimer);
    const document = this.workspace.bodyDocument();
    if (document !== this.countedDocument) {
      this.syncCount(document);
    } else {
      this.countTimer = window.setTimeout(() => this.syncCount(this.workspace.bodyDocument()), 150);
    }
  }

  private syncCount(document: Document | null): void {
    this.countTimer = undefined;
    this.countedDocument = document;
    const count = document ? countCharacters(document) : 0;
    this.characters.textContent = `${count.toLocaleString("zh-CN")} 个字符`;
  }
}
