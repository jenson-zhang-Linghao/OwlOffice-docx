import { t } from "../locale";
import type { SortKind, SortOptions, SortOrder, SortTargetInfo } from "../../edit/SortCommand";

/** 「排序文字」弹窗：按段落或表格列升序/降序排序。 */
export class SortDialog {
  private readonly root: HTMLDivElement;
  private readonly columnSelect: HTMLSelectElement;
  private readonly kindSelect: HTMLSelectElement;
  private readonly hintEl: HTMLElement;
  private order: SortOrder = "asc";
  private hasHeader = false;
  private onSubmit: ((options: SortOptions) => void) | null = null;

  constructor(overlayHost = document.body) {
    this.root = document.createElement("div");
    this.root.className = "ho-word-color-dialog ho-word-sort-dialog";
    this.root.hidden = true;
    this.root.innerHTML = `
      <div class="ho-word-color-card ho-word-sort-card" role="dialog" aria-label="${t("排序")}">
        <div class="ho-word-color-title">${t("排序文字")}</div>
        <div class="ho-word-sort-hint" data-sort-hint></div>
        <div class="ho-word-enclosed-fields">
          <label>${t("主要关键字：")}
            <select data-sort-col></select>
          </label>
          <label>${t("类型：")}
            <select data-sort-kind>
              <option value="text">${t("拼音（文本）")}</option>
              <option value="number">${t("数字")}</option>
              <option value="date">${t("日期")}</option>
            </select>
          </label>
          <div class="ho-word-sort-radios">
            <label><input type="radio" name="ho-word-sort-order" value="asc" checked /> ${t("升序")}</label>
            <label><input type="radio" name="ho-word-sort-order" value="desc" /> ${t("降序")}</label>
          </div>
          <div class="ho-word-sort-radios">
            <label><input type="radio" name="ho-word-sort-header" value="no" checked /> ${t("无标题行")}</label>
            <label><input type="radio" name="ho-word-sort-header" value="yes" /> ${t("有标题行")}</label>
          </div>
        </div>
        <div class="ho-word-color-foot">
          <div></div>
          <div class="ho-word-color-actions">
            <button type="button" data-sort-ok>${t("确定")}</button>
            <button type="button" data-sort-cancel>${t("取消")}</button>
          </div>
        </div>
      </div>`;
    overlayHost.append(this.root);

    this.columnSelect = this.root.querySelector("[data-sort-col]") as HTMLSelectElement;
    this.kindSelect = this.root.querySelector("[data-sort-kind]") as HTMLSelectElement;
    this.hintEl = this.root.querySelector("[data-sort-hint]") as HTMLElement;

    this.root.addEventListener("mousedown", (event) => event.stopPropagation());
    this.root.addEventListener("click", (event) => {
      event.stopPropagation();
      const target = event.target as HTMLElement;
      if (target === this.root || target.dataset.sortCancel != null) {
        this.close();
        return;
      }
      if (target.dataset.sortOk != null) {
        this.commit();
      }
    });
    this.root.addEventListener("change", (event) => {
      const target = event.target as HTMLInputElement;
      if (target.name === "ho-word-sort-order") {
        this.order = target.value === "desc" ? "desc" : "asc";
      } else if (target.name === "ho-word-sort-header") {
        this.hasHeader = target.value === "yes";
      }
    });
    this.root.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        event.preventDefault();
        this.close();
      } else if (event.key === "Enter") {
        event.preventDefault();
        this.commit();
      }
    });
  }

  open(info: SortTargetInfo, onSubmit: (options: SortOptions) => void): void {
    this.onSubmit = onSubmit;
    this.order = "asc";
    this.hasHeader = !!info.headerRows;
    this.kindSelect.value = "text";
    this.root.querySelectorAll<HTMLInputElement>('input[name="ho-word-sort-order"]').forEach((el) => {
      el.checked = el.value === "asc";
    });
    this.root.querySelectorAll<HTMLInputElement>('input[name="ho-word-sort-header"]').forEach((el) => {
      el.checked = el.value === (this.hasHeader ? "yes" : "no");
      el.disabled = this.hasHeader;
    });
    if (info.mode === "table") {
      this.hintEl.textContent = t("当前表格共 {count} 行", { count: info.count })
        + (info.headerRows ? t("，保留前 {count} 行重复标题", { count: info.headerRows }) : "");
      this.columnSelect.innerHTML = Array.from({ length: info.columnCount }, (_, idx) => {
        return `<option value="${idx}">${t("列")} ${idx + 1}</option>`;
      }).join("");
      this.columnSelect.value = String(info.activeColumn);
    } else {
      this.hintEl.textContent = t("将对 {count} 个段落排序", { count: info.count });
      this.columnSelect.innerHTML = `<option value="0">${t("段落数")}</option>`;
      this.columnSelect.value = "0";
    }
    this.root.hidden = false;
    this.kindSelect.focus();
  }

  dispose(): void {
    this.close();
    this.root.remove();
  }

  close(): void {
    this.root.hidden = true;
    this.onSubmit = null;
  }

  private commit(): void {
    const submit = this.onSubmit;
    if (!submit) {
      this.close();
      return;
    }
    const options: SortOptions = {
      order: this.order,
      kind: this.kindSelect.value as SortKind,
      hasHeader: this.hasHeader,
      columnIndex: Number(this.columnSelect.value) || 0,
    };
    this.close();
    submit(options);
  }
}
