import { columnCount, defaultColumnGap, columnGeometry } from "../../layout/page/Columns";
import { columnSpace, dimensionKeys, validPage, type PageDimensions, type PagePatch } from "../../edit/PageLayoutCommand";
import { cmToPx, pxToCm, ptToPx, pxToPt } from "../../shared/units";
import { t } from "../locale";
import type { Workspace } from "../workspace/Workspace";

export type LayoutHost = Pick<Workspace, "pageLayoutState" | "setPageLayout" | "insertColumnBreak" | "insertContinuousSection">;
type State = NonNullable<ReturnType<LayoutHost["pageLayoutState"]>>;
type Key = keyof PageDimensions;

const sizes = {
  A3: [29.7, 42], A4: [21, 29.7], A5: [14.8, 21],
  B5: [17.6, 25], Letter: [21.59, 27.94], Legal: [21.59, 35.56],
} as const;

function cm(px: number): number {
  return Number(pxToCm(px).toFixed(2));
}

function paper(d: PageDimensions): string {
  const short = pxToCm(Math.min(d.pageWidthPx, d.pageHeightPx));
  const long = pxToCm(Math.max(d.pageWidthPx, d.pageHeightPx));
  return Object.entries(sizes).find(([, [w, h]]) => Math.abs(w - short) < .03 && Math.abs(h - long) < .03)?.[0] ?? "";
}

export function layoutMarkup(): string {
  const tool = (field: string, label: string, path: string) => `
    <button type="button" class="ho-word-big" data-layout-field="${field}">
      <svg class="ho-word-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round" aria-hidden="true">${path}</svg>
      <span>${label}</span>
    </button>`;
  return `<div class="ho-word-ribbon-page" data-page="layout" hidden>
    <section class="ho-word-group" role="group" aria-label="${t("页面设置")}">
      <div class="ho-word-group-body">
        ${tool("topMarginPx", t("页边距"), '<rect x="4" y="2" width="16" height="20" rx="1"/><rect x="7" y="6" width="10" height="12" stroke="#285f9b" stroke-dasharray="2 1"/>')}
        ${tool("orientation", t("纸张方向"), '<path d="M4 17H2V2H14V7"/><rect x="6" y="9" width="16" height="12" fill="#eaf2fb"/><path d="M9 13h10M9 16h7" stroke="#285f9b"/>')}
        ${tool("paper", t("纸张大小"), '<rect x="2" y="7" width="15" height="15" rx="1"/><path d="M2 3h15M2 1v4M17 1v4M21 7v15M19 7h4M19 22h4" stroke="#285f9b"/>')}
        ${tool("columns", t("分栏"), '<rect x="3" y="3" width="18" height="18" rx="1"/><path d="M6 7h4m4 0h4M6 10h4m4 0h4M6 13h4m4 0h4M6 16h4m4 0h4"/>')}
        <button type="button" class="ho-word-big" data-column-break disabled title="${t("在多栏正文的光标处换栏")}">
          <svg class="ho-word-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true">
            <path d="M3 4h7M3 8h7M3 12h7M14 12h7M14 16h7M14 20h7"/>
            <path d="M3 17h5q4 0 4-5V8q0-3 3-3h5m-3-3 3 3-3 3" stroke="#285f9b"/>
          </svg><span>${t("分栏符")}</span>
        </button>
        <button type="button" class="ho-word-big" data-continuous disabled title="${t("在当前段落前插入连续分节符")}">
          <svg class="ho-word-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true">
            <path d="M3 3h18M3 7h18M3 16h7m4 0h7M3 20h7m4 0h7"/><path stroke="#285f9b" stroke-dasharray="2 2" d="M2 11.5h20"/>
          </svg><span>${t("连续分节")}</span>
        </button>
        ${tool("grid", t("文档网格"), '<rect x="3" y="3" width="18" height="18"/><path d="M9 3v18M15 3v18M3 9h18M3 15h18" stroke="#285f9b"/>')}
        ${tool("headerFromEdgePx", t("页眉页脚"), '<rect x="4" y="2" width="16" height="20" rx="1"/><path d="M5 6h14M5 18h14" stroke="#285f9b" stroke-dasharray="2 1"/><path d="M8 10h8M8 13h6"/>')}
      </div>
    </section>
    <button type="button" class="ho-word-layout-summary" data-layout-field="paper"></button>
  </div>`;
}

function fields(): string {
  const field = (key: Key, label: string) => `<label>${label}<input type="number" step="any" name="${key}" required></label>`;
  return `<h2>${t("页面设置")} <small>${t("厘米")}</small></h2>
    <form>
      <div class="ho-word-layout-grid">
        <div class="ho-word-reference-fields">
          <label>${t("纸张大小")}<select name="paper">
            ${Object.keys(sizes).map(name => `<option>${name}</option>`).join("")}
            <option value="">${t("自定义")}</option>
          </select></label>
          <label>${t("纸张方向")}<select name="orientation">
            <option value="portrait">${t("纵向")}</option><option value="landscape">${t("横向")}</option>
          </select></label>
          ${field("pageWidthPx", t("宽度"))}${field("pageHeightPx", t("高度"))}
          ${field("topMarginPx", t("上边距"))}${field("bottomMarginPx", t("下边距"))}
          ${field("leftMarginPx", t("左边距"))}${field("rightMarginPx", t("右边距"))}
          ${field("headerFromEdgePx", t("页眉距顶端"))}${field("footerFromEdgePx", t("页脚距底端"))}
          <label>${t("分栏方式")}<select name="columns"></select></label>
          <label>${t("栏间距")}<input type="number" min="0" step="any" name="gap" required></label>
          <label hidden>${t("左栏宽度")}<input name="leftColumn" type="number" step="any" required></label>
          <label hidden>${t("右栏宽度")}<input name="rightColumn" type="number" readonly></label>
          ${field("gutterPx", t("装订线"))}
          <label class="ho-word-column-rule"><input type="checkbox" name="rule">${t("分隔线")}</label>
          <label class="ho-word-grid-type">${t("文档网格")}<select name="grid">
            <option value="default">${t("无网格")}</option>
            <option value="lines">${t("只指定行网格")}</option>
            <option value="linesAndChars">${t("行和字符网格")}</option>
            <option value="snapToChars">${t("字符对齐网格")}</option>
          </select></label>
          <label hidden>${t("行跨度（磅）")}<input type="number" name="pitch" step="any" min="1" max="1584" required></label>
          <label hidden>${t("字符间距增量（磅）")}<input type="number" name="charSpace" step="any" max="1584" required></label>
          <label>${t("应用范围")}<select name="scope"><option value="section"></option>
            <option value="all">${t("整篇文档")}</option></select></label>
        </div>
        <div class="ho-word-layout-preview">
          <strong>${t("预览")}</strong>
          <div class="ho-word-layout-stage"><div class="ho-word-layout-sheet"><div></div><i></i><i></i></div></div>
          <output></output>
        </div>
      </div>
      <div role="alert"></div>
      <div class="ho-word-reference-actions">
        <button type="button">${t("取消")}</button><button type="submit">${t("确定")}</button>
      </div>
    </form>`;
}

export class LayoutTools {
  private panel: HTMLElement;
  private dialog = document.createElement("dialog");
  private state?: State;
  private values!: PageDimensions;
  private touched = new Set<Key>();
  private rotated = false;
  private gridChanges = new Set<string>();
  private columnsChanged = false;
  private gap = defaultColumnGap;
  private leftWidth = 0;

  private splitWidth(): number {
    return columnSpace(this.values, this.state!.topGutter) - this.gap;
  }

  private columns(): State["columns"] {
    if (!this.columnsChanged) return this.state?.columns;
    const mode = this.control("columns").value;
    if (["left", "right", "custom"].includes(mode)) {
      const total = this.splitWidth();
      const left = mode === "custom" ? this.leftWidth : total * (mode === "left" ? 1 : 2) / 3;
      return { count: 2, equalWidth: false, spacingPx: this.gap,
        items: [{ widthPx: left, spacingPx: this.gap }, { widthPx: total - left }],
        separator: (this.control("rule") as HTMLInputElement).checked };
    }
    const count = Number(mode);
    if (!count) return this.state?.columns;
    if (count === 1) return undefined;
    return { count, items: [], equalWidth: true, spacingPx: this.gap,
      separator: (this.control("rule") as HTMLInputElement).checked };
  }

  constructor(root: HTMLElement, private host?: LayoutHost, overlay = document.body) {
    this.panel = root.querySelector('[data-page="layout"]')!;
    this.panel.addEventListener("click", this.open);
    this.dialog.className = "ho-word-reference-dialog ho-word-layout-dialog";
    this.dialog.setAttribute("aria-label", t("页面设置"));
    this.dialog.innerHTML = fields();
    this.dialog.querySelector("button")!.onclick = () => this.dialog.close();
    this.dialog.querySelector("form")!.onsubmit = event => {
      event.preventDefault();
      if (!this.state || !this.preview()) return;
      const patch: PagePatch = {};
      const grid = this.control("grid").value;
      const changed = this.gridChanges.has("grid");
      if (changed) patch.docGridType = grid;
      if (grid !== "default" && (changed || this.gridChanges.has("pitch"))) {
        patch.linePitchPx = ptToPx(Number(this.control("pitch").value));
      }
      if (["linesAndChars", "snapToChars"].includes(grid) && (changed || this.gridChanges.has("charSpace"))) {
        patch.gridCharSpace = Math.round(Number(this.control("charSpace").value) * 4096);
      }
      if (this.columnsChanged && this.control("columns").value) patch.columns = this.columns();
      for (const key of this.touched) patch[key] = this.values[key];
      if (this.rotated && !this.touched.has("pageWidthPx")) {
        patch.orientation = this.values.pageWidthPx > this.values.pageHeightPx ? "landscape" : "portrait";
      }
      const scope = this.control("scope").value === "all" ? "all" : this.state.index;
      const invalid = this.host?.setPageLayout(scope, patch);
      if (invalid != null) {
        this.error(t("第 {n} 节没有足够的排版空间。", { n: invalid + 1 }));
        return;
      }
      this.dialog.close();
      this.sync();
    };
    this.dialog.addEventListener("input", this.input);
    overlay.append(this.dialog);
  }

  destroy(): void {
    this.panel.removeEventListener("click", this.open);
    if (this.dialog.open) this.dialog.close();
    this.dialog.remove();
  }

  sync(): void {
    const state = this.host?.pageLayoutState();
    this.panel.querySelector<HTMLButtonElement>("[data-continuous]")!.disabled = !state?.canSplit;
    this.panel.querySelector<HTMLButtonElement>("[data-column-break]")!.disabled = !state?.canBreak;
    if (!state) return;
    const d = state.values;
    const info = this.panel.querySelector<HTMLElement>(".ho-word-layout-summary")!;
    const orientation = d.pageWidthPx > d.pageHeightPx ? t("横向") : t("纵向");
    info.textContent = [t("第 {n} 节", { n: state.index + 1 }), paper(d) || t("自定义"), orientation,
      columnCount(state.columns) > 1 ? t("{n} 栏", { n: columnCount(state.columns) }) : ""].filter(Boolean).join(" · ") +
      "\n" + cm(d.pageWidthPx) + " × " + cm(d.pageHeightPx) + " " + t("厘米");
  }

  private control(name: string): HTMLInputElement | HTMLSelectElement {
    return this.dialog.querySelector(`[name="${name}"]`)!;
  }

  private open = (event: MouseEvent) => {
    if ((event.target as Element).closest("[data-continuous]")) {
      this.host?.insertContinuousSection();
      this.sync();
      return;
    }
    if ((event.target as Element).closest("[data-column-break]")) {
      this.host?.insertColumnBreak();
      return;
    }
    const field = (event.target as Element).closest<HTMLElement>("[data-layout-field]")?.dataset.layoutField;
    const state = this.host?.pageLayoutState();
    if (!field || !state) return;
    this.state = state;
    this.values = { ...state.values };
    this.touched.clear();
    this.gridChanges.clear();
    this.control("grid").value = state.grid;
    this.control("pitch").value = String(Number(pxToPt(state.pitch || ptToPx(18)).toFixed(3)));
    this.control("charSpace").value = String(Number(((state.charSpace ?? 0) / 4096).toFixed(4)));
    this.rotated = false;
    this.columnsChanged = false;
    const select = this.control("columns") as HTMLSelectElement;
    const count = columnCount(state.columns);
    const geometry = columnGeometry(state.columns, columnSpace(this.values, state.topGutter));
    const split = state.columns?.equalWidth === false && count === 2 && !!geometry;
    const custom = (state.columns?.equalWidth === false && !split) || count > 44;
    select.replaceChildren();
    const option = (value: string, text: string) => {
      const item = document.createElement("option");
      item.value = value;
      item.textContent = text;
      select.append(item);
    };
    if (custom) option("", t("保留不等宽分栏"));
    option("1", t("单栏"));
    option("2", t("等宽双栏"));
    option("left", t("左窄右宽"));
    option("right", t("左宽右窄"));
    option("custom", t("自定义双栏"));
    for (let n = 3; n <= 44; n++) option(String(n), t("{n} 栏", { n }));
    select.value = custom ? "" : split ? "custom" : String(count);
    this.gap = geometry?.gaps[0] ?? state.columns?.spacingPx ?? defaultColumnGap;
    this.leftWidth = split ? geometry.widths[0] : this.splitWidth() / 2;
    this.control("leftColumn").value = String(cm(this.leftWidth));
    this.control("gap").value = String(cm(this.gap));
    (this.control("rule") as HTMLInputElement).checked = !!state.columns?.separator;
    const scope = this.control("scope") as HTMLSelectElement;
    scope.options[0].textContent = t("第 {n} 节", { n: state.index + 1 });
    scope.value = state.count > 1 ? "section" : "all";
    scope.disabled = state.count === 1;
    for (const key of dimensionKeys) this.control(key).value = String(cm(this.values[key]));
    this.syncSize();
    this.preview();
    this.dialog.showModal();
    this.control(field).focus();
  };

  private syncSize(): void {
    this.control("paper").value = paper(this.values);
    this.control("orientation").value = this.values.pageWidthPx > this.values.pageHeightPx ? "landscape" : "portrait";
  }

  private input = (event: Event) => {
    const input = event.target as HTMLInputElement | HTMLSelectElement;
    const d = this.values;
    if (["grid", "pitch", "charSpace"].includes(input.name)) {
      this.gridChanges.add(input.name);
    } else if (["columns", "gap", "rule", "leftColumn"].includes(input.name)) {
      this.columnsChanged = true;
      if (input.name === "columns" && input.value === "custom") {
        this.leftWidth = this.splitWidth() / 2;
        this.control("leftColumn").value = String(cm(this.leftWidth));
      }
      if (input.name === "leftColumn") this.leftWidth = cmToPx((input as HTMLInputElement).valueAsNumber);
      if (input.name === "gap") this.gap = cmToPx((input as HTMLInputElement).valueAsNumber);
    } else if (input.name === "orientation" || input.name === "paper") {
      const size = sizes[this.control("paper").value as keyof typeof sizes];
      if (input.name === "paper" && !size) {
        this.control("pageWidthPx").focus();
        return;
      }
      if (input.name === "paper") {
        d.pageWidthPx = cmToPx(size[0]);
        d.pageHeightPx = cmToPx(size[1]);
        this.touched.add("pageWidthPx").add("pageHeightPx");
      } else this.rotated = true;
      if ((this.control("orientation").value === "landscape") !== (d.pageWidthPx > d.pageHeightPx)) {
        [d.pageWidthPx, d.pageHeightPx] = [d.pageHeightPx, d.pageWidthPx];
      }
      this.control("pageWidthPx").value = String(cm(d.pageWidthPx));
      this.control("pageHeightPx").value = String(cm(d.pageHeightPx));
    } else if (input instanceof HTMLInputElement) {
      const key = input.name as Key;
      d[key] = cmToPx(input.valueAsNumber);
      this.touched.add(key);
      if (key === "pageWidthPx" || key === "pageHeightPx") {
        this.touched.add("pageWidthPx").add("pageHeightPx");
        this.syncSize();
      }
    }
    this.preview();
  };

  private error(message: string): void {
    this.dialog.querySelector<HTMLElement>('[role="alert"]')!.textContent = message;
  }

  private preview(): boolean {
    const d = this.values;
    const state = this.state!;
    const cols = this.columns();
    const count = columnCount(cols);
    const mode = this.control("columns").value;
    const multi = count > 1 && !!mode;
    this.control("gap").disabled = this.control("rule").disabled = !multi;
    const geometry = columnGeometry(cols, columnSpace(d, state.topGutter));
    const left = this.control("leftColumn") as HTMLInputElement;
    const right = this.control("rightColumn");
    const split = ["left", "right", "custom"].includes(mode);
    left.parentElement!.hidden = right.parentElement!.hidden = !split;
    left.disabled = right.disabled = !split;
    left.readOnly = mode !== "custom";
    if (split) {
      if (left.readOnly || !this.columnsChanged) {
        this.leftWidth = geometry?.widths[0] ?? this.splitWidth() / 2;
        left.value = String(cm(this.leftWidth));
      }
      right.value = geometry ? String(cm(geometry.widths[1])) : "";
    }
    const grid = this.control("grid").value;
    const pitch = this.control("pitch") as HTMLInputElement;
    const charSpace = this.control("charSpace") as HTMLInputElement;
    pitch.parentElement!.hidden = pitch.disabled = grid === "default";
    charSpace.parentElement!.hidden = charSpace.disabled = !["linesAndChars", "snapToChars"].includes(grid);
    const step = ptToPx(pitch.valueAsNumber);
    const advance = state.normalSize + ptToPx(charSpace.valueAsNumber);
    const gridOK = (pitch.disabled || (pitch.valueAsNumber >= 1 && pitch.valueAsNumber <= 1584)) &&
      (charSpace.disabled || (advance >= 1 && advance <= (geometry ? Math.min(...geometry.widths) : columnSpace(d, state.topGutter))));
    const validSize = validPage(d, state.topGutter);
    const valid = gridOK && validSize && (!multi || !!geometry);
    const sheet = this.dialog.querySelector<HTMLElement>(".ho-word-layout-sheet")!;
    sheet.hidden = !valid;
    this.error(valid ? "" : !gridOK ? t("请检查行跨度和字符间距。") : validSize ? t("请调整栏宽和间距，确保每栏有足够空间。") : t("请检查纸张尺寸、页边距和页眉页脚距离，确保正文有足够空间。"));
    this.dialog.querySelector("output")!.textContent = valid ? cm(d.pageWidthPx) + " × " + cm(d.pageHeightPx) + " " + t("厘米") : "";
    if (!valid) return false;
    const scale = Math.min(156 / d.pageWidthPx, 210 / d.pageHeightPx);
    const px = (n: number) => Math.abs(n) * scale + "px";
    sheet.style.width = px(d.pageWidthPx);
    sheet.style.height = px(d.pageHeightPx);
    const gutter = state.topGutter ? 0 : d.gutterPx;
    const body = sheet.querySelector("div")!;
    body.replaceChildren();
    body.style.gap = "0";
    for (let i = 0; i < (geometry?.count ?? 1); i++) {
      const span = document.createElement("span");
      if (!pitch.disabled) {
        const row = Math.max(2, step * scale);
        const chars = charSpace.disabled ? "" :
          `repeating-linear-gradient(to right, transparent 0 ${Math.max(1, advance * scale - .5)}px, #fff 0 ${Math.max(1.5, advance * scale)}px),`;
        span.style.background = chars + `repeating-linear-gradient(to bottom, #d5e1f0 0 1px, transparent 1px ${row}px)`;
      }
      if (geometry) {
        span.style.flexGrow = String(geometry.widths[i]);
        const gap = geometry.gaps[i - 1] ?? 0;
        span.style.marginLeft = px(gap);
        if (i && cols?.separator) {
          span.className = "has-rule";
          span.style.setProperty("--rule", "-" + px(gap / 2));
        }
      }
      body.append(span);
    }
    body.style.inset = [
      Math.abs(d.topMarginPx) + (state.topGutter ? d.gutterPx : 0),
      d.rightMarginPx + (state.rtlGutter ? gutter : 0), d.bottomMarginPx,
      d.leftMarginPx + (state.rtlGutter ? 0 : gutter),
    ].map(px).join(" ");
    const [header, footer] = sheet.querySelectorAll("i");
    header.style.top = px(d.headerFromEdgePx);
    footer.style.bottom = px(d.footerFromEdgePx);
    return true;
  }
}
