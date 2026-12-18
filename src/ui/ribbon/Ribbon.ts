import { layoutMarkup, LayoutTools, type LayoutHost } from "./LayoutTools";
import { currentLocale, localizedListHeading, supportedLocale, t, type Locale } from "../locale";
import { DEMO_DOCUMENTS } from "../../demoDocuments";
import type { BandSlot } from "../../edit/HeaderFooterCommand";
import type { PageNumberField } from "../../model/document/PageLabel";
import type { FormatAction, LineSpacingPreset, ParagraphGapPreset } from "../../edit/FormatCommand";
import type {
  AlignAction,
  AlignReference,
  DistributeAction,
  LayerOrderAction,
  RotateAction,
} from "../../edit/ArrangeCommand";
import type { AsianLayoutAction, AsianLayoutStateInfo } from "../../edit/AsianLayoutCommand";
import type { EnclosedAction, EnclosedStateInfo } from "../../edit/EnclosedCommand";
import type { SortOptions, SortTargetInfo } from "../../edit/SortCommand";
import type { AsianLayoutKind } from "../../model/inline/AsianLayout";
import type { CaseMode } from "../../edit/ChangeCaseCommand";
import type { FormatPainterMode } from "../../edit/FormatPainter";
import type { FindQuery, FindStatus } from "../../edit/Find";
import type { OutlineAction } from "../../edit/OutlineCommand";
import {
  DEFAULT_BULLET,
  DEFAULT_NUMBERING,
  multilevelSamples,
  numberingPresetKey,
  numberingSamples,
  PRESET_BULLETS,
  PRESET_MULTILEVELS,
  PRESET_NUMBERINGS,
  type MultilevelLevelSpec,
  type MultilevelPreset,
  type MultilevelPreviewRow,
  type NumberingPreset,
} from "../../edit/OutlineNumbering";
import type { PicturePlace, PictureWrap } from "../../edit/PictureTransform";
import { isPictureCrop, NO_CROP, PICTURE_STYLES, type PictureAppearance, type PictureAppearanceAction } from "../../model/graphic/PictureAppearance";
import type { TableBorderFlags, TableBorderMode, TableBorderPen } from "../../edit/TableBorderApplier";
import type { TableLayoutAction, TableLayoutState } from "../../edit/TableLayout";
import { isGalleryStyle, STYLE_GALLERY, type GalleryStyleKey } from "../../model/style/StyleGallery";
import { isCoverTemplate, type CoverTemplateId } from "../../model/document/CoverPage";
import {
  DEFAULT_SHAPE_LINE_WIDTH,
  SHAPE_PRESET_ITEMS,
  SHAPE_STYLE_PRESETS,
  type ShapePreset,
  type TextBoxDirection,
  type TextBoxFormat,
} from "../../model/graphic/Shape";
import { cmToPx, ptToPx, pxToCm, pxToPt } from "../../shared/units";
import { cssFontStack } from "../../layout/measure/FontSpec";
import { AsianLayoutDialog } from "./AsianLayoutDialog";
import { BorderMenu } from "./BorderMenu";
import { BulletDialog } from "./BulletDialog";
import { ColorDialog } from "./ColorDialog";
import { coverGalleryMarkup } from "./CoverGalleryMarkup";
import { EnclosedDialog } from "./EnclosedDialog";
import { MultilevelDialog } from "./MultilevelDialog";
import { NumberingDialog } from "./NumberingDialog";
import { SortDialog } from "./SortDialog";
import { normalizeColor, shadingColorPaletteMarkup, textColorPaletteMarkup } from "./ColorPalette";
import { fontSelectMarkup, isListedFont } from "./FontList";
import { iconButton, RibbonIcons } from "./RibbonIcons";
import { REVIEW_STATS, reviewMarkup, wordCountMarkup, type ReviewState, type ReviewStats } from "./ReviewMarkup";
import { referenceMarkup, ReferenceTools, type ReferenceHost } from "./ReferenceTools";
import { viewMarkup, ViewTools, type ViewHost } from "./ViewTools";
import type { ReviewDirection } from "../../edit/ReviewNavigation";
import { styleGalleryMarkup } from "./StyleGalleryMarkup";
import { paintTableGrid, tableGridMarkup } from "./TableGrid";
import { pictureAdjustmentMarkup, pictureCropMarkup, pictureStylesMarkup, readPictureFormatAction } from "./PictureToolsMarkup";
import { readTableAction, tableLayoutMarkup } from "./TableLayoutMarkup";
import { textBoxToolsMarkup } from "./TextBoxToolsMarkup";
import type { WordTopBarControl, WordTopBarOptions } from "./TopBarOptions";

export interface RibbonHost {
  setBrowsing?(active: boolean): void;
  changeLocale?(locale: Locale): void;
  showDemos?: boolean;
  topBar?: WordTopBarOptions;
  view?: ViewHost;
  pageLayout?: LayoutHost;
  references?: ReferenceHost;
  applyFormat(action: FormatAction): void;
  applyCase?(mode: CaseMode): void;
  applyEnclosed?(action: EnclosedAction): void;
  inspectEnclosed?(): EnclosedStateInfo;
  applyAsianLayout?(action: AsianLayoutAction): void;
  inspectAsianLayout?(kind?: AsianLayoutKind): AsianLayoutStateInfo;
  applySort?(options: SortOptions): void;
  inspectSort?(): SortTargetInfo;
  toggleShowMarks?(): void;
  applyShading?(color: string): void;
  applyOutline(action: OutlineAction): void;
  applyTableBorder(mode: TableBorderMode): void;
  setBorderPen(pen: Partial<TableBorderPen>): void;
  undo(): void;
  redo(): void;
  newBlank(): void;
  formatState(): RibbonState;
  openFile(): void;
  writeOriginal?(): void;
  saveFile(format?: "doc" | "docx"): void;
  insertTable(rows?: number, cols?: number): void;
  insertCoverPage(template: CoverTemplateId): void;
  removeCoverPage(): void;
  drawTextBox(direction: TextBoxDirection): void;
  insertPageBreak(): void;
  insertBlankPage(): void;
  insertPicture(): void;
  applyPictureWrap(wrap: PictureWrap): void;
  applyPicturePlace(place: PicturePlace): void;
  applyPictureSize(widthPx: number, heightPx: number, lockAspect: boolean): void;
  applyPictureAppearance?(action: PictureAppearanceAction): void;
  applyPicturePixels?(action: "compress" | "remove-background"): Promise<boolean>;
  replacePicture?(): void;
  applyTextBoxFormat(change: TextBoxFormat): void;
  applyLayerOrder?(action: LayerOrderAction): void;
  applyAlign?(action: AlignAction, reference: AlignReference): void;
  applyDistribute?(action: DistributeAction): void;
  applyRotate?(action: RotateAction): void;
  toggleSelectionPane?(): void;
  editHeader(): void;
  editFooter(): void;
  bandTools?: {
    close(): void;
    move(direction: -1 | 1): void;
    toggleBody(): void;
    toggleLink(): void;
    distance(slot: BandSlot, pixels: number): void;
    date(): void;
    field(field: PageNumberField): void;
  };
  insertTableRow(): void;
  deleteTableRow(): void;
  insertTableColumn(): void;
  deleteTableColumn(): void;
  mergeTableCells(): void;
  splitTableCell(): void;
  applyTableLayout?(action: TableLayoutAction): void;
  insertToc(): void;
  insertPageNumber(): void;
  applyLink(raw: string): void;
  clearLink(): void;
  beginComment(): void;
  reviewState?(): ReviewState;
  reviewStats?(): ReviewStats | undefined;
  navigateComment?(direction: ReviewDirection): void;
  deleteComment?(): void;
  toggleComments?(): void;
  navigateRevision?(direction: ReviewDirection): void;
  toggleTrackRevisions?(): void;
  addFootnote(text: string): void;
  showNote(id: string): void;
  acceptRevision(): void;
  rejectRevision(): void;
  toggleTitlePage(): void;
  toggleEvenOdd(): void;
  print(): void;
  cut(): void;
  copy(): void;
  paste(): void;
  startFormatPainter?(locked: boolean): void;
  cancelFormatPainter?(): void;
  findNext(query: FindQuery): FindStatus;
  findPrev(query: FindQuery): FindStatus;
  replaceMatch(query: FindQuery, replacement: string): FindStatus;
  replaceAllMatches(query: FindQuery, replacement: string): FindStatus;
  closeFind(): void;
}

export interface RibbonState {
  fontFamily: string;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  color: string;
  highlight: string;
  shading?: boolean;
  enclosed?: boolean;
  asianLayout?: boolean;
  showMarks?: boolean;
  paraShading?: string;
  align: string;
  indent: "none" | "first2" | "hang2" | "left2" | "right2";
  canIndentLess: boolean;
  lineSpacing: LineSpacingPreset;
  paraGap: ParagraphGapPreset;
  vertAlign?: "superscript" | "subscript" | "baseline";
  paragraphStyle?: GalleryStyleKey;
  characterStyle?: GalleryStyleKey;
  canUndo: boolean;
  canRedo: boolean;
  hasDoc: boolean;
  coverTemplate?: CoverTemplateId;
  drawingTextBox?: TextBoxDirection;
  caption: string;
  inTable: boolean;
  tableLayout?: TableLayoutState;
  inPicture: boolean;
  pictureIsTextBox?: boolean;
  pictureImageUrl?: string;
  pictureAppearance?: PictureAppearance;
  pictureDescription?: string;
  pictureCanEditPixels?: boolean;
  textBoxFormat?: TextBoxFormat;
  pictureWrap?: PictureWrap;
  picturePlace?: PicturePlace | "custom";
  pictureWidth?: number;
  pictureHeight?: number;
  pictureLock?: boolean;
  selectionPaneOpen?: boolean;
  pictureCanDistribute?: boolean;
  pictureRotation?: number;
  pictureFlipH?: boolean;
  pictureFlipV?: boolean;
  borderPen: TableBorderPen;
  borderFlags?: TableBorderFlags;
  titlePg: boolean;
  evenAndOdd: boolean;
  band?: {
    slot: BandSlot;
    showBody: boolean;
    previous: boolean;
    next: boolean;
    linkAvailable: boolean;
    linked: boolean;
    headerDistance: number;
    footerDistance: number;
  };
  /** 当前段的编号级别，从 0 起。没有编号时缺省。 */
  listLevel?: number;
  /** 当前段的项目符号字符。不是项目符号时缺省。 */
  bulletGlyph?: string;
  /** 当前文档中已使用或定义的项目符号字符列表。 */
  documentBullets?: string[];
  /** 当前段的编号格式。不是普通编号列表时缺省。 */
  numberingFormat?: NumberingPreset;
  /** 当前文档中已使用或定义的编号格式列表。 */
  documentNumberings?: NumberingPreset[];
  /** 当前列表的 1~3 级预览行。不在列表中时缺省。 */
  currentList?: MultilevelPreviewRow[];
  /** 当前命中的多级列表预设 ID。 */
  multilevelId?: string;
  link?: string;
  notes?: { id: string; text: string }[];
  formatPainter?: FormatPainterMode;
}

const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const HIGHLIGHTS = ["#FFFF00", "#00FF00", "#00FFFF", "#FF00FF", "#0000FF", "#FF0000", "#000080", "#008080", "#008000", "#800080", "#800000", "#808000", "#808080", "#C0C0C0"];

type RibbonPage = "layout" | "home" | "insert" | "references" | "review" | "view" | "table" | "picture" | "band";

let nextGalleryId = 0;

export class Ribbon {
  private view: ViewTools;
  private layoutTools: LayoutTools;
  private references: ReferenceTools;
  private readonly galleryId = ++nextGalleryId;
  readonly el: HTMLElement;
  private readonly borders = new BorderMenu();
  private dialogs: ReturnType<typeof createDialogs>;
  private lastFindStatus?: { status: FindStatus; empty: boolean };
  private lastParaShading = "#D9D9D9";
  private recentBullets: string[] = [DEFAULT_BULLET];
  private recentNumberings: NumberingPreset[] = [DEFAULT_NUMBERING];
  private customMultilevel?: MultilevelLevelSpec[];
  private page: RibbonPage = "home";
  private hadPicture = false;
  private hadBand = false;
  private pictureFeedbackTimer?: number;
  private alignReference: AlignReference = "margin";
  private topBar: WordTopBarOptions;
  private readOnly = false;
  private locked = false;

  constructor(host: HTMLElement, private readonly actions: RibbonHost, private readonly overlayHost = document.body) {
    this.el = host;
    this.topBar = { ...actions.topBar };
    this.dialogs = createDialogs(overlayHost);
    host.classList.add("ho-word-ribbon");
    host.innerHTML = this.markup();
    this.syncTopBar();
    this.layoutTools = new LayoutTools(host, actions.pageLayout, overlayHost);
    this.view = new ViewTools(host, actions.view, overlayHost);
    this.references = new ReferenceTools(host, actions.references, overlayHost);
    host.addEventListener("mousedown", this.onMouseDown);
    host.addEventListener("click", this.onClick);
    host.addEventListener("dblclick", this.onDoubleClick);
    host.addEventListener("mouseover", this.onTableGridHover);
    host.addEventListener("change", this.onChange);
    host.addEventListener("submit", this.onTableFormSubmit);
    host.addEventListener("submit", this.onPictureFormSubmit);
    host.addEventListener("keydown", this.onKeyDown);
    host.addEventListener("scroll", this.onRibbonScroll, true);
    window.addEventListener("resize", this.placeOpenMenus);
    document.addEventListener("pointerdown", this.onDocumentDown, true);
    document.addEventListener("mousedown", this.onDocumentDown, true);
    document.addEventListener("keydown", this.onDocumentKeyDown, true);
    this.sync();
  }

  destroy(): void {
    this.disposeChrome();
    this.el.removeEventListener("mousedown", this.onMouseDown);
    this.el.removeEventListener("click", this.onClick);
    this.el.removeEventListener("dblclick", this.onDoubleClick);
    this.el.removeEventListener("mouseover", this.onTableGridHover);
    this.el.removeEventListener("change", this.onChange);
    this.el.removeEventListener("submit", this.onTableFormSubmit);
    this.el.removeEventListener("submit", this.onPictureFormSubmit);
    window.clearTimeout(this.pictureFeedbackTimer);
    this.el.removeEventListener("keydown", this.onKeyDown);
    this.el.removeEventListener("scroll", this.onRibbonScroll, true);
    window.removeEventListener("resize", this.placeOpenMenus);
    document.removeEventListener("pointerdown", this.onDocumentDown, true);
    document.removeEventListener("mousedown", this.onDocumentDown, true);
    document.removeEventListener("keydown", this.onDocumentKeyDown, true);
  }

  refreshLocale(): void {
    const findOpen = !this.el.querySelector<HTMLElement>("[data-findbar]")?.hidden;
    const query = this.findQuery();
    const replacement = this.el.querySelector<HTMLInputElement>("[data-replace]")?.value ?? "";
    const focusLanguage = document.activeElement?.hasAttribute("data-locale");

    this.disposeChrome();
    this.el.innerHTML = this.markup();
    this.syncTopBar();
    this.dialogs = createDialogs(this.overlayHost);
    this.layoutTools = new LayoutTools(this.el, this.actions.pageLayout, this.overlayHost);
    this.view = new ViewTools(this.el, this.actions.view, this.overlayHost);
    this.references = new ReferenceTools(this.el, this.actions.references, this.overlayHost);
    this.showPage(this.page);
    this.sync();

    if (findOpen) {
      this.el.querySelector<HTMLElement>("[data-findbar]")!.hidden = false;
      this.el.querySelector<HTMLInputElement>("[data-find]")!.value = query.text;
      this.el.querySelector<HTMLInputElement>("[data-replace]")!.value = replacement;
      this.el.querySelector<HTMLInputElement>("[data-match-case]")!.checked = query.matchCase;
      if (this.lastFindStatus) this.showFindStatus(this.lastFindStatus.status, this.lastFindStatus.empty);
    }
    if (focusLanguage) this.el.querySelector<HTMLSelectElement>("[data-locale]")?.focus();
  }

  setReadOnly(active: boolean, locked: boolean): void {
    if (active === this.readOnly && locked === this.locked) return;
    this.closeDrops();
    if (active) {
      if (!this.el.querySelector<HTMLElement>("[data-findbar]")?.hidden) this.closeFind();
      const overlays = this.el.closest(".ho-word-app")?.querySelector(".ho-word-overlays");
      overlays?.querySelectorAll<HTMLDialogElement>("dialog[open]").forEach(dialog => dialog.close());
    }
    this.readOnly = active;
    this.locked = locked;
    this.syncTopBar();
    this.showPage(this.page);
  }

  setTopBar(options: WordTopBarOptions): void {
    Object.assign(this.topBar, options);
    this.syncTopBar();
  }

  private syncTopBar(): void {
    this.el.querySelector<HTMLElement>(".ho-word-tabs")!.hidden = this.readOnly;
    this.el.querySelector<HTMLElement>(".ho-word-reading-tools")!.hidden = !this.readOnly;
    this.el.querySelector<HTMLElement>('[data-reading="edit"]')!.hidden = this.locked;
    this.el.classList.toggle("is-reading", this.readOnly);
    const toolbar = this.el.querySelector<HTMLElement>(".ho-word-qat")!;
    let hasVisibleControl = false;
    let separator: HTMLElement | undefined;
    for (const control of toolbar.children) {
      if (!(control instanceof HTMLElement)) continue;
      if (control.classList.contains("ho-word-qat-split")) {
        control.hidden = true;
        separator = control;
        continue;
      }
      const key = control.dataset.topBarControl as WordTopBarControl | undefined;
      const visible = key === "saveAs" ? this.topBar.saveAs ?? this.topBar.save : key && this.topBar[key];
      control.hidden = key !== undefined && (visible === false ||
        (this.readOnly && key !== "open" && key !== "print" && key !== "locale"));
      if (control.hidden) continue;
      if (separator && hasVisibleControl) separator.hidden = false;
      separator = undefined;
      hasVisibleControl = true;
    }
    toolbar.hidden = !hasVisibleControl;
  }

  private disposeChrome(): void {
    this.layoutTools.destroy();
    this.view.destroy();
    this.references.destroy();
    this.el.querySelector<HTMLDialogElement>(".ho-word-review-stats[open]")?.close();
    for (const dialog of Object.values(this.dialogs)) dialog.dispose();
  }

  private onDocumentDown = (event: Event): void => {
    const target = event.target as Node | null;
    if (!target) {
      return;
    }
    if (target instanceof Element && target.closest(".ho-word-color-dialog")) {
      return;
    }
    const open = this.el.querySelectorAll<HTMLElement>(".ho-word-drop.is-open");
    if (!open.length) {
      return;
    }
    for (const drop of open) {
      if (drop.contains(target)) {
        return;
      }
    }
    this.closeDrops();
    if (document.activeElement instanceof HTMLElement && this.el.contains(document.activeElement)) {
      document.activeElement.blur();
    }
  };

  private onDocumentKeyDown = (event: KeyboardEvent): void => {
    if (event.key === "Escape" && this.el.querySelector(".ho-word-drop.is-open")) {
      const popover = this.el.querySelector(".ho-word-drop.is-open:is(.ho-table-drop, .ho-picture-drop, .ho-word-demo-drop, :has(> [data-ribbon-gallery]))");
      if (popover?.contains(document.activeElement)) {
        popover.querySelector<HTMLButtonElement>("[data-drop-toggle]")?.focus();
        event.preventDefault();
      }
      this.closeDrops();
    }
  };

  private onMouseDown = (event: MouseEvent): void => {
    const target = event.target as HTMLElement;
    if (target.closest("select, option, input, textarea, .ho-word-color-dialog, .ho-word-demo-menu a")) {
      return;
    }
    event.preventDefault();
  };

  sync(revealTableLayout = false): void {
    const state = this.actions.formatState();
    this.el.querySelector("[data-caption]")!.textContent = state.caption;
    if (this.readOnly) {
      const view = this.actions.view?.viewState();
      for (const button of this.el.querySelectorAll<HTMLButtonElement>("[data-reading][aria-pressed]")) {
        const active = button.dataset.reading === "navigation" ? view?.navigationOpen : view?.zoomMode === button.dataset.reading;
        button.setAttribute("aria-pressed", String(!!active));
      }
      return;
    }
    this.toggle("bold", state.bold);
    this.toggle("italic", state.italic);
    this.toggle("underline", state.underline);
    this.toggle("strike", state.strike);
    this.toggle("superscript", state.vertAlign === "superscript");
    this.toggle("subscript", state.vertAlign === "subscript");
    this.toggle("shading", !!state.shading);
    this.toggle("enclosed", !!state.enclosed);
    this.toggle("show-marks", !!state.showMarks);
    this.el.querySelector(".ho-word-asian-drop > [data-drop-toggle]")?.classList.toggle("is-on", !!state.asianLayout);
    this.toggle("align-left", state.align === "left" || state.align === "start" || !state.align);
    this.toggle("align-center", state.align === "center");
    this.toggle("align-right", state.align === "right" || state.align === "end");
    this.toggle("align-both", state.align === "both" || state.align === "justify");
    this.toggle("title-page", state.titlePg);
    this.toggle("even-odd", state.evenAndOdd);
    const painter = state.formatPainter ?? "off";
    const painterBtn = this.el.querySelector<HTMLButtonElement>("[data-act='format-painter']");
    if (painterBtn) {
      painterBtn.classList.toggle("is-on", painter !== "off");
      painterBtn.classList.toggle("is-locked", painter === "locked");
      painterBtn.title =
        painter === "locked"
          ? t("格式刷（连续模式）：再次点击或按 Esc 退出")
          : painter === "once"
            ? t("格式刷（单次模式）：在目标处单击或拖选以应用格式，按 Esc 退出")
            : t("格式刷：单击刷一次，双击连续刷 (Ctrl+Shift+C / Ctrl+Shift+V)");
    }
    this.setDisabled("undo", !state.canUndo);
    this.setDisabled("redo", !state.canRedo);
    const font = this.el.querySelector<HTMLSelectElement>("[data-select=font]");
    const size = this.el.querySelector<HTMLSelectElement>("[data-select=size]");
    if (font) {
      if (state.fontFamily && !isListedFont(state.fontFamily)) {
        this.ensureDocFont(font, state.fontFamily);
      }
      font.value = state.fontFamily || "宋体";
    }
    if (size) {
      const nearest = SIZES.reduce((best, item) =>
        Math.abs(item - state.fontSizePt) < Math.abs(best - state.fontSizePt) ? item : best,
      );
      size.value = String(nearest);
    }
    const color = this.el.querySelector<HTMLElement>("[data-swatch=color]");
    if (color) {
      color.style.background = state.color && state.color !== "auto" ? state.color : "#111111";
    }
    const current = normalizeColor(state.color);
    this.el.querySelectorAll<HTMLElement>(".ho-word-palette-text [data-color]").forEach((button) => {
      button.classList.toggle("is-on", normalizeColor(button.dataset.color) === current);
    });
    const fill = this.el.querySelector<HTMLElement>("[data-swatch=highlight]");
    if (fill) {
      fill.style.background = state.highlight && state.highlight !== "none" ? state.highlight : "#ffffff";
    }
    const paraShadeSwatch = this.el.querySelector<HTMLElement>("[data-swatch=para-shading]");
    if (paraShadeSwatch) {
      paraShadeSwatch.style.background =
        state.paraShading && state.paraShading !== "none" ? state.paraShading : this.lastParaShading;
    }
    const shadeCurrent = state.paraShading && state.paraShading !== "none" ? normalizeColor(state.paraShading) : "none";
    this.el.querySelectorAll<HTMLElement>(".ho-word-palette-shading [data-para-shade]").forEach((button) => {
      button.classList.toggle("is-on", normalizeColor(button.dataset.paraShade) === shadeCurrent);
    });
    this.borders.sync(this.el, state.borderFlags, state.borderPen.size, state.borderPen.color, state.hasDoc);
    this.el.querySelectorAll<HTMLElement>("[data-outline='level']").forEach((button) => {
      button.classList.toggle(
        "is-on",
        !state.bulletGlyph && !state.numberingFormat && state.listLevel != null && Number(button.dataset.ilvl) === state.listLevel,
      );
    });
    this.syncBullets(state);
    this.syncNumberings(state);
    this.syncMultilevel(state);
    const link = this.el.querySelector<HTMLInputElement>("[data-link-url]");
    if (link && document.activeElement !== link) {
      link.value = state.link ?? "";
    }
    this.el.querySelectorAll<HTMLButtonElement>("[data-act=new-comment]").forEach((comment) => {
      comment.disabled = !state.hasDoc;
    });
    const notes = this.el.querySelector("[data-note-list]");
    if (notes) {
      notes.innerHTML = noteList(state.notes ?? []);
    }
    const hasBand = !!state.band;
    this.el.querySelector<HTMLButtonElement>("[data-tab=band]")!.hidden = !hasBand;
    const enteredBand = hasBand && !this.hadBand;
    if (enteredBand) {
      this.closeDrops();
      this.showPage("band");
    } else if (!hasBand && this.page === "band") {
      this.showPage("home");
    }
    this.hadBand = hasBand;
    if (state.band) this.syncBandTools(state.band);

    const tableTab = this.el.querySelector<HTMLButtonElement>("[data-tab=table]");
    if (tableTab) {
      tableTab.hidden = !state.inTable;
    }
    const pictureTab = this.el.querySelector<HTMLButtonElement>("[data-tab=picture]");
    if (pictureTab) {
      pictureTab.hidden = !state.inPicture;
      pictureTab.textContent = state.pictureIsTextBox ? t("文本框工具") : t("图片工具");
    }
    if (state.inPicture && !this.hadPicture && !enteredBand) {
      this.showPage("picture");
    } else if (!state.inPicture && this.page === "picture") {
      this.showPage(hasBand ? "band" : "home");
    }
    this.hadPicture = state.inPicture;
    if (revealTableLayout && state.inTable && this.page !== "table" && !enteredBand) {
      this.closeDrops();
      this.showPage("table");
    } else if (!state.inTable && this.page === "table") {
      this.closeDrops();
      this.showPage(hasBand ? "band" : "home");
    }
    if (this.page === "table" && state.tableLayout) this.syncTableLayout(state.tableLayout);
    if (this.page === "picture") this.syncPictureAppearance(state);
    if (this.page === "review") this.syncReview(state.hasDoc);
    if (this.page === "references") this.references.sync(state.hasDoc);
    if (this.page === "layout") this.layoutTools.sync();
    if (this.page === "view") this.view.sync(state.hasDoc);
    this.el.querySelectorAll<HTMLElement>("[data-picture-wrap]").forEach((button) => {
      button.classList.toggle("is-on", button.dataset.pictureWrap === state.pictureWrap);
    });
    this.el.querySelectorAll<HTMLElement>("[data-picture-place]").forEach((button) => {
      button.classList.toggle("is-on", button.dataset.picturePlace === state.picturePlace);
    });
    const width = this.el.querySelector<HTMLInputElement>("[data-picture-size=width]");
    const height = this.el.querySelector<HTMLInputElement>("[data-picture-size=height]");
    if (width && document.activeElement !== width) {
      width.value = cmText(state.pictureWidth);
    }
    if (height && document.activeElement !== height) {
      height.value = cmText(state.pictureHeight);
    }
    const lock = this.el.querySelector<HTMLInputElement>("[data-picture-lock]");
    if (lock) {
      lock.checked = state.pictureLock !== false;
    }
    this.toggle("selection-pane", !!state.selectionPaneOpen);
    this.el.querySelectorAll<HTMLElement>("[data-act=selection-pane]").forEach((button) => {
      button.classList.toggle("is-on", !!state.selectionPaneOpen);
      button.setAttribute("aria-pressed", String(!!state.selectionPaneOpen));
    });
    this.el.querySelectorAll<HTMLElement>("[data-align-ref]").forEach((button) => {
      button.classList.toggle("is-on", button.dataset.alignRef === this.alignReference);
    });
    this.el.querySelectorAll<HTMLButtonElement>("[data-picture-distribute]").forEach((button) => {
      button.disabled = !state.pictureCanDistribute;
    });
    this.el.querySelectorAll<HTMLElement>("[data-picture-rotate=flipH]").forEach((button) => {
      button.classList.toggle("is-on", !!state.pictureFlipH);
    });
    this.el.querySelectorAll<HTMLElement>("[data-picture-rotate=flipV]").forEach((button) => {
      button.classList.toggle("is-on", !!state.pictureFlipV);
    });
    this.syncTextBoxTools(state.textBoxFormat);
    this.setDisabled("indent-less", !state.canIndentLess);
    this.markChoice("[data-indent]", firstLineKind(state.indent));
    this.markChoice("[data-spacing]", state.lineSpacing);
    this.markChoice("[data-gap]", state.paraGap);
    this.el.querySelectorAll<HTMLButtonElement>("[data-style]").forEach((button) => {
      const key = button.dataset.style;
      if (key && isGalleryStyle(key)) {
        const active = key === (STYLE_GALLERY[key].type === "paragraph" ? state.paragraphStyle : state.characterStyle);
        button.classList.toggle("is-on", active);
        button.setAttribute("aria-pressed", String(active));
      }
      button.disabled = !state.hasDoc;
    });
    this.el.querySelectorAll<HTMLButtonElement>(".ho-word-style-trigger, .ho-word-style-clear").forEach((button) => {
      button.disabled = !state.hasDoc;
    });
    this.el.querySelectorAll<HTMLButtonElement>("[data-cover-template]").forEach((button) => {
      const active = button.dataset.coverTemplate === state.coverTemplate;
      button.classList.toggle("is-on", active);
      button.setAttribute("aria-pressed", String(active));
      button.disabled = !state.hasDoc;
    });
    const coverTrigger = this.el.querySelector<HTMLButtonElement>(".ho-word-cover-trigger");
    if (coverTrigger) {
      coverTrigger.disabled = !state.hasDoc;
    }
    this.setDisabled("remove-cover", !state.coverTemplate);
    const textBoxTrigger = this.el.querySelector<HTMLButtonElement>(".ho-word-textbox-trigger");
    if (textBoxTrigger) {
      textBoxTrigger.disabled = !state.hasDoc;
      textBoxTrigger.classList.toggle("is-on", !!state.drawingTextBox);
    }
  }

  private ensureDocFont(select: HTMLSelectElement, family: string): void {
    if ([...select.options].some((option) => option.value === family)) {
      return;
    }
    let group = select.querySelector<HTMLOptGroupElement>("optgroup[data-doc-fonts]");
    if (!group) {
      group = document.createElement("optgroup");
      group.label = t("文档字体");
      group.dataset.docFonts = "1";
      select.append(group);
    }
    const extra = document.createElement("option");
    extra.value = family;
    extra.textContent = family;
    extra.style.fontFamily = cssFontStack(family);
    group.append(extra);
  }

  private markChoice(selector: string, value: string): void {
    this.el.querySelectorAll<HTMLElement>(selector).forEach((item) => {
      const key = item.dataset.indent ?? item.dataset.spacing ?? item.dataset.gap;
      item.classList.toggle("is-on", key === value);
    });
  }

  private syncTextBoxTools(format: TextBoxFormat | undefined): void {
    this.el.querySelectorAll<HTMLElement>("[data-textbox-tools]").forEach((group) => {
      group.hidden = !format;
    });
    if (!format) {
      return;
    }
    const direction = format.textDirection ?? "horizontal";
    const alignment = format.textAlign ?? "start";
    const preset = format.preset ?? "rect";
    const lineWidth = format.lineWidth || DEFAULT_SHAPE_LINE_WIDTH;
    const currentWidth = this.el.querySelector("[data-textbox-current-width]");
    if (currentWidth) {
      currentWidth.textContent = t("{size} 磅", { size: Number(pxToPt(lineWidth).toFixed(2)) });
    }
    const mark = (button: HTMLElement, active: boolean) => {
      button.classList.toggle("is-on", active);
      button.setAttribute("aria-pressed", String(active));
    };
    this.el.querySelectorAll<HTMLElement>("[data-shape-preset]").forEach((button) => {
      mark(button, button.dataset.shapePreset === preset);
    });
    this.el.querySelectorAll<HTMLElement>("[data-shape-style]").forEach((button) => {
      const style = SHAPE_STYLE_PRESETS.find((item) => item.id === button.dataset.shapeStyle);
      const sameFill = style ? normalizeColor(style.fill) === normalizeColor(format.fill) : false;
      const sameLine = style ? normalizeColor(style.line) === normalizeColor(format.line) : false;
      const sameWidth = style ? Math.abs((style.lineWidth ?? DEFAULT_SHAPE_LINE_WIDTH) - lineWidth) < 0.05 : false;
      mark(button, !!style && sameFill && sameLine && (!style.line || sameWidth));
    });
    this.el.querySelectorAll<HTMLElement>("[data-textbox-direction]").forEach((button) => {
      mark(button, button.dataset.textboxDirection === direction);
    });
    this.el.querySelectorAll<HTMLElement>("[data-textbox-align]").forEach((button) => {
      const value = button.dataset.textboxAlign;
      if (value === "start") {
        button.textContent = direction === "vertical" ? t("靠右") : t("顶端");
      } else if (value === "end") {
        button.textContent = direction === "vertical" ? t("靠左") : t("底端");
      }
      mark(button, value === alignment);
    });
    this.el.querySelectorAll<HTMLElement>("[data-textbox-line-width]").forEach((button) => {
      mark(button, Math.abs(ptToPx(Number(button.dataset.textboxLineWidth)) - lineWidth) < 0.01);
    });
    for (const target of ["fill", "line"] as const) {
      const drop = this.el.querySelector(`[data-textbox-paint=${target}]`);
      const swatch = drop?.querySelector<HTMLElement>("[data-textbox-swatch]");
      const color = format[target];
      if (swatch) {
        swatch.style.backgroundColor = color ?? "";
        swatch.classList.toggle("is-none", !color);
      }
      drop?.querySelectorAll<HTMLElement>("[data-textbox-color]").forEach((button) => {
        const value = button.dataset.textboxColor;
        mark(button, color ? value !== "none" && normalizeColor(value) === normalizeColor(color) : value === "none");
      });
    }
  }

  private onTextBoxFormatClick(el: HTMLElement): boolean {
    if (!el.closest("[data-textbox-tools]")) {
      return false;
    }
    const target = el.closest<HTMLElement>("[data-textbox-paint]")?.dataset.textboxPaint;
    if ((target === "fill" || target === "line") && el.closest("[data-textbox-custom-color]")) {
      this.closeDrops();
      const current = this.actions.formatState().textBoxFormat?.[target];
      this.dialogs.color.open(current ?? (target === "fill" ? "#FFFFFF" : "#41566C"), (hex) => {
        this.actions.applyTextBoxFormat({ [target]: hex });
        this.sync();
      });
      return true;
    }
    const preset = el.closest<HTMLElement>("[data-shape-preset]")?.dataset.shapePreset;
    const styleId = el.closest<HTMLElement>("[data-shape-style]")?.dataset.shapeStyle;
    const color = el.closest<HTMLElement>("[data-textbox-color]")?.dataset.textboxColor;
    const lineWidth = Number(el.closest<HTMLElement>("[data-textbox-line-width]")?.dataset.textboxLineWidth);
    const direction = el.closest<HTMLElement>("[data-textbox-direction]")?.dataset.textboxDirection;
    const alignment = el.closest<HTMLElement>("[data-textbox-align]")?.dataset.textboxAlign;
    let change: TextBoxFormat;
    if (preset && SHAPE_PRESET_ITEMS.some((item) => item.preset === preset)) {
      change = { preset: preset as ShapePreset };
    } else if (styleId) {
      const style = SHAPE_STYLE_PRESETS.find((item) => item.id === styleId);
      if (!style) {
        return false;
      }
      change = {
        fill: style.fill,
        line: style.line,
        lineWidth: style.lineWidth ?? DEFAULT_SHAPE_LINE_WIDTH,
      };
    } else if (color && (target === "fill" || target === "line")) {
      change = { [target]: color === "none" ? undefined : color };
    } else if (lineWidth > 0) {
      change = { lineWidth: ptToPx(lineWidth) };
    } else if (direction === "horizontal" || direction === "vertical") {
      change = { textDirection: direction };
    } else if (alignment === "start" || alignment === "center" || alignment === "end") {
      change = { textAlign: alignment };
    } else {
      return false;
    }
    this.closeDrops();
    this.actions.applyTextBoxFormat(change);
    this.sync();
    return true;
  }

  private onClick = (event: Event): void => {
    const el = event.target as HTMLElement;
    if (this.readOnly) {
      const action = el.closest<HTMLElement>("[data-reading]")?.dataset.reading;
      if (action) {
        this.closeDrops();
        if (action === "edit" && !this.locked) this.actions.setBrowsing?.(false);
        else if (action === "navigation") this.actions.view?.toggleNavigationPane();
        else if (action === "find") this.openFind();
        else if (action === "copy") this.actions.copy();
        else if (action === "page" || action === "width") this.actions.view?.fitView(action);
        return;
      }
      if (!el.closest('.ho-word-demo-drop, [data-act="open"], [data-act="print"]')) return;
    } else if (el.closest('[data-view-action="read"]')) {
      this.actions.setBrowsing?.(true);
      return;
    }
    const pictureTool = el.closest<HTMLButtonElement>("[data-picture-format]");
    if (pictureTool) {
      event.preventDefault();
      this.runPictureFormat(pictureTool);
      return;
    }
    const pictureFile = el.closest<HTMLButtonElement>("[data-picture-file]");
    if (pictureFile) {
      this.closeDrops();
      const action = pictureFile.dataset.pictureFile;
      if (action === "replace") this.actions.replacePicture?.();
      if (action === "compress" || action === "remove-background") void this.runPicturePixels(action);
      return;
    }
    if (el.closest(".ho-picture-form")) return;
    const tableTool = el.closest<HTMLButtonElement>("[data-table-tool]");
    if (tableTool) {
      event.preventDefault();
      this.runTableTool(tableTool);
      return;
    }
    const moreSection = el.closest<HTMLButtonElement>("[data-table-more-section]");
    if (moreSection) {
      this.toggleTableMoreSection(moreSection);
      return;
    }
    if (el.closest(".ho-table-form, .ho-table-more-panel")) return;
    if (this.onTextBoxFormatClick(el)) {
      return;
    }
    const chip = el.closest<HTMLElement>("[data-color], [data-fill], [data-border-color], [data-border]");
    if (chip?.dataset.borderColor) {
      this.actions.setBorderPen({ color: chip.dataset.borderColor });
      this.sync();
      return;
    }
    if (chip?.dataset.border) {
      this.actions.applyTableBorder(chip.dataset.border as TableBorderMode);
      this.closeDrops();
      this.sync();
      return;
    }
    const bulletSymbol = el.closest<HTMLElement>("[data-bullet-symbol]")?.dataset.bulletSymbol;
    if (bulletSymbol) {
      const symbol = this.rememberBullet(bulletSymbol);
      this.actions.applyOutline({ type: "bullet", symbol });
      this.closeDrops();
      this.sync();
      return;
    }
    if (el.closest("[data-bullet-custom]")) {
      this.closeDrops();
      const current = this.actions.formatState().bulletGlyph ?? this.recentBullets[0] ?? DEFAULT_BULLET;
      this.dialogs.bullet.open(current, (symbol) => {
        const picked = this.rememberBullet(symbol);
        this.actions.applyOutline({ type: "bullet", symbol: picked });
        this.sync();
      });
      return;
    }
    const numCard = el.closest<HTMLElement>("[data-num-fmt]");
    if (numCard?.dataset.numFmt) {
      const preset = this.rememberNumbering({
        numFmt: numCard.dataset.numFmt,
        lvlText: numCard.dataset.numText ?? "%1.",
        start: Number(numCard.dataset.numStart ?? "1") || 1,
      });
      this.actions.applyOutline({ type: "numbering", ...preset });
      this.closeDrops();
      this.sync();
      return;
    }
    if (el.closest("[data-num-custom]")) {
      this.closeDrops();
      const current = this.actions.formatState().numberingFormat ?? this.recentNumberings[0] ?? DEFAULT_NUMBERING;
      this.dialogs.numbering.open(current, (preset) => {
        const picked = this.rememberNumbering(preset);
        this.actions.applyOutline({ type: "numbering", ...picked });
        this.sync();
      });
      return;
    }
    const multilevelId = el.closest<HTMLElement>("[data-ml-preset]")?.dataset.mlPreset;
    if (multilevelId) {
      this.actions.applyOutline({ type: "multilevel", presetId: multilevelId });
      this.closeDrops();
      this.sync();
      return;
    }
    const mlCustom = el.closest<HTMLElement>("[data-ml-custom]")?.dataset.mlCustom;
    if (mlCustom) {
      this.closeDrops();
      const title = mlCustom === "style" ? t("定义新的列表样式") : t("定义新的多级列表");
      this.dialogs.multilevel.open(title, this.customMultilevel, (levels, linkHeading) => {
        this.customMultilevel = levels;
        this.actions.applyOutline({ type: "multilevel", levels, linkHeading });
        this.sync();
      });
      return;
    }
    const outline = el.closest<HTMLElement>("[data-outline]");
    if (outline?.dataset.outline) {
      const kind = outline.dataset.outline;
      if (kind === "level") {
        this.actions.applyOutline({ type: "level", ilvl: Number(outline.dataset.ilvl) });
      } else if (kind === "apply" || kind === "promote" || kind === "demote" || kind === "clear") {
        this.actions.applyOutline({ type: kind });
      }
      this.closeDrops();
      this.sync();
      return;
    }
    if (chip?.dataset.color) {
      this.actions.applyFormat({ type: "color", value: chip.dataset.color });
      this.closeDrops();
      this.sync();
      return;
    }
    if (chip?.dataset.fill) {
      this.actions.applyFormat({ type: "highlight", value: chip.dataset.fill });
      this.closeDrops();
      this.sync();
      return;
    }
    const paraShade = el.closest<HTMLElement>("[data-para-shade]")?.dataset.paraShade;
    if (paraShade) {
      if (paraShade !== "none") {
        this.lastParaShading = paraShade;
      }
      this.actions.applyShading?.(paraShade);
      this.closeDrops();
      this.sync();
      return;
    }
    const asianKind = el.closest<HTMLElement>("[data-asian-layout]")?.dataset.asianLayout;
    if (asianKind) {
      this.closeDrops();
      if (asianKind === "remove") {
        this.actions.applyAsianLayout?.({ type: "remove" });
        this.sync();
        return;
      }
      if (isAsianKind(asianKind)) {
        const initial = this.actions.inspectAsianLayout?.(asianKind) ?? {
          text: "",
          spec: { kind: asianKind, brackets: "round", fitWidthPx: 48, compress: true },
          active: false,
        };
        this.dialogs.asian.open(asianKind, initial, (action) => {
          this.actions.applyAsianLayout?.(action);
          this.sync();
        });
      }
      return;
    }
    const caseMode = el.closest<HTMLElement>("[data-case]")?.dataset.case;
    if (caseMode && isCaseMode(caseMode)) {
      this.actions.applyCase?.(caseMode);
      this.closeDrops();
      this.sync();
      return;
    }
    const indent = el.closest<HTMLElement>("[data-indent]")?.dataset.indent;
    if (indent && isIndent(indent)) {
      this.actions.applyFormat({ type: "indent", value: indent });
      this.closeDrops();
      this.sync();
      return;
    }
    const spacing = el.closest<HTMLElement>("[data-spacing]")?.dataset.spacing;
    if (spacing && isSpacing(spacing)) {
      this.actions.applyFormat({ type: "lineSpacing", value: spacing });
      this.closeDrops();
      this.sync();
      return;
    }
    const gap = el.closest<HTMLElement>("[data-gap]")?.dataset.gap;
    if (gap && isGap(gap)) {
      this.actions.applyFormat({ type: "paraGap", value: gap });
      this.closeDrops();
      this.sync();
      return;
    }
    const style = el.closest<HTMLElement>("[data-style]")?.dataset.style;
    if (style && isGalleryStyle(style)) {
      this.actions.applyFormat({ type: "style", value: style });
      this.closeDrops();
      this.sync();
      return;
    }
    const cover = el.closest<HTMLElement>("[data-cover-template]")?.dataset.coverTemplate;
    if (cover && isCoverTemplate(cover)) {
      this.closeDrops();
      this.actions.insertCoverPage(cover);
      this.sync();
      return;
    }
    const textBox = el.closest<HTMLElement>("[data-draw-textbox]")?.dataset.drawTextbox;
    if (textBox === "horizontal" || textBox === "vertical") {
      this.closeDrops();
      this.actions.drawTextBox(textBox);
      this.sync();
      return;
    }
    const tableCell = el.closest<HTMLElement>("[data-table-rows]");
    if (tableCell?.dataset.tableRows && tableCell.dataset.tableCols) {
      this.actions.insertTable(Number(tableCell.dataset.tableRows), Number(tableCell.dataset.tableCols));
      this.closeDrops();
      this.sync();
      return;
    }
    const custom = el.closest<HTMLElement>("[data-custom-color]");
    if (custom?.dataset.customColor === "text" || custom?.dataset.customColor === "fill" || custom?.dataset.customColor === "para-shading") {
      const kind = custom.dataset.customColor;
      this.closeDrops();
      const state = this.actions.formatState();
      const initial = kind === "text" ? state.color : kind === "fill" ? state.highlight : state.paraShading;
      this.dialogs.color.open(initial && initial !== "none" && initial !== "auto" ? initial : "#000000", (hex) => {
        if (kind === "para-shading") {
          this.lastParaShading = hex;
          this.actions.applyShading?.(hex);
        } else {
          this.actions.applyFormat(kind === "text" ? { type: "color", value: hex } : { type: "highlight", value: hex });
        }
        this.sync();
      });
      return;
    }
    const noteId = el.closest<HTMLElement>("[data-note-id]")?.dataset.noteId;
    if (noteId) {
      this.actions.showNote(noteId);
      this.closeDrops();
      this.sync();
      return;
    }
    if (el.closest("[data-keep-drop], .ho-word-color-dialog")) {
      return;
    }
    const toggle = el.closest<HTMLElement>("[data-drop-toggle]");
    if (toggle) {
      if (toggle.closest(".ho-word-border-drop")?.classList.contains("is-disabled")) {
        return;
      }
      const drop = toggle.closest<HTMLElement>(".ho-word-drop");
      const open = drop?.classList.contains("is-open");
      this.closeDrops();
      drop?.classList.toggle("is-open", !open);
      if (drop && !open) {
        if (drop.classList.contains("ho-picture-drop")) this.preparePictureForm(drop);
        if (drop.classList.contains("ho-table-drop") && !drop.hasAttribute("data-table-more")) {
          this.prepareTableForm(drop);
        }
        const gallery = drop.querySelector("[data-ribbon-gallery]");
        if (gallery || toggle.hasAttribute("aria-expanded")) {
          toggle.setAttribute("aria-expanded", "true");
        }
        if (gallery) {
          this.placeGallery();
          if (event instanceof MouseEvent && event.detail === 0 && document.activeElement === toggle) {
            const selected = gallery.querySelector<HTMLButtonElement>("button.is-on") ?? gallery.querySelector<HTMLButtonElement>("button");
            selected?.focus();
          }
        } else {
          requestAnimationFrame(() => this.placeOpenDrop(drop));
        }
      }
      return;
    }
    const wrap = el.closest<HTMLElement>("[data-picture-wrap]")?.dataset.pictureWrap;
    if (wrap && isPictureWrap(wrap)) {
      this.actions.applyPictureWrap(wrap);
      this.closeDrops();
      this.sync();
      return;
    }
    const place = el.closest<HTMLElement>("[data-picture-place]")?.dataset.picturePlace;
    if (place && isPicturePlace(place)) {
      this.actions.applyPicturePlace(place);
      this.closeDrops();
      this.sync();
      return;
    }
    const layer = el.closest<HTMLElement>("[data-picture-layer]")?.dataset.pictureLayer;
    if (layer && isLayerOrderAction(layer)) {
      this.actions.applyLayerOrder?.(layer);
      this.closeDrops();
      this.sync();
      return;
    }
    const alignRef = el.closest<HTMLElement>("[data-align-ref]")?.dataset.alignRef;
    if (alignRef === "margin" || alignRef === "page") {
      this.alignReference = alignRef;
      this.sync();
      return;
    }
    const align = el.closest<HTMLElement>("[data-picture-align]")?.dataset.pictureAlign;
    if (align && isAlignAction(align)) {
      this.actions.applyAlign?.(align, this.alignReference);
      this.closeDrops();
      this.sync();
      return;
    }
    const distribute = el.closest<HTMLElement>("[data-picture-distribute]")?.dataset.pictureDistribute;
    if (distribute === "distributeH" || distribute === "distributeV") {
      this.actions.applyDistribute?.(distribute);
      this.closeDrops();
      this.sync();
      return;
    }
    const rotate = el.closest<HTMLElement>("[data-picture-rotate]")?.dataset.pictureRotate;
    if (rotate && isRotateAction(rotate)) {
      this.actions.applyRotate?.(rotate);
      this.closeDrops();
      this.sync();
      return;
    }
    const tab = el.closest<HTMLElement>("[data-tab]");
    const page = tab?.dataset.tab;
    if (page === "home" || page === "insert" || page === "layout" || page === "references" || page === "review" || page === "view" || page === "table" || page === "picture" || page === "band") {
      this.closeDrops();
      this.showPage(page);
      if (page !== "home" && page !== "insert") this.sync();
      return;
    }
    this.closeDrops();
    const target = el.closest<HTMLElement>("[data-act]");
    if (!target) {
      return;
    }
    const act = target.dataset.act;
    if (act === "undo") {
      this.actions.undo();
    } else if (act === "redo") {
      this.actions.redo();
    } else if (act === "new") {
      this.actions.newBlank();
    } else if (act === "open") {
      this.actions.openFile();
    } else if (act === "write-original") {
      this.actions.writeOriginal?.();
    } else if (act === "save") {
      this.actions.saveFile();
    } else if (act === "save-doc" || act === "save-docx") {
      this.actions.saveFile(act === "save-doc" ? "doc" : "docx");
    } else if (act === "cut") {
      this.actions.cut();
    } else if (act === "copy") {
      this.actions.copy();
    } else if (act === "paste") {
      this.actions.paste();
    } else if (act === "format-painter") {
      const mode = this.actions.formatState().formatPainter ?? "off";
      if (event instanceof MouseEvent && event.detail >= 2) {
        this.actions.startFormatPainter?.(true);
      } else if (mode === "off") {
        this.actions.startFormatPainter?.(false);
      } else {
        this.actions.cancelFormatPainter?.();
      }
    } else if (act === "insert-table") {
      this.actions.insertTable();
    } else if (act === "insert-page-break") {
      this.actions.insertPageBreak();
    } else if (act === "remove-cover") {
      this.actions.removeCoverPage();
    } else if (act === "insert-blank-page") {
      this.actions.insertBlankPage();
    } else if (act === "insert-picture") {
      this.actions.insertPicture();
    } else if (act === "edit-header") {
      this.actions.editHeader();
    } else if (act === "edit-footer") {
      this.actions.editFooter();
    } else if (act === "band-close") {
      this.actions.bandTools?.close();
    } else if (act === "band-previous" || act === "band-next") {
      this.actions.bandTools?.move(act === "band-previous" ? -1 : 1);
    } else if (act === "band-body") {
      this.actions.bandTools?.toggleBody();
    } else if (act === "band-link") {
      this.actions.bandTools?.toggleLink();
    } else if (act === "band-date") {
      this.actions.bandTools?.date();
    } else if (act === "band-page-number") {
      this.actions.bandTools?.field("PAGE");
    } else if (act === "insert-row") {
      this.actions.insertTableRow();
    } else if (act === "delete-row") {
      this.actions.deleteTableRow();
    } else if (act === "insert-col") {
      this.actions.insertTableColumn();
    } else if (act === "delete-col") {
      this.actions.deleteTableColumn();
    } else if (act === "merge-cells") {
      this.actions.mergeTableCells();
    } else if (act === "split-cell") {
      this.actions.splitTableCell();
    } else if (act === "apply-link") {
      const input = this.el.querySelector<HTMLInputElement>("[data-link-url]");
      this.actions.applyLink(input?.value ?? "");
    } else if (act === "clear-link") {
      this.actions.clearLink();
    } else if (act === "new-comment") {
      this.actions.beginComment();
    } else if (act === "delete-comment") {
      this.actions.deleteComment?.();
    } else if (act === "previous-comment" || act === "next-comment") {
      this.actions.navigateComment?.(act === "previous-comment" ? -1 : 1);
    } else if (act === "show-comments") {
      this.actions.toggleComments?.();
    } else if (act === "previous-revision" || act === "next-revision") {
      this.actions.navigateRevision?.(act === "previous-revision" ? -1 : 1);
    } else if (act === "track-revisions") {
      this.actions.toggleTrackRevisions?.();
    } else if (act === "word-count") {
      this.openWordCount();
      return;
    } else if (act === "add-note") {
      const input = this.el.querySelector<HTMLInputElement>("[data-note-text]");
      this.actions.addFootnote(input?.value ?? "");
      if (input) {
        input.value = "";
      }
    } else if (act === "accept-revision") {
      this.actions.acceptRevision();
    } else if (act === "reject-revision") {
      this.actions.rejectRevision();
    } else if (act === "insert-toc") {
      this.actions.insertToc();
    } else if (act === "page-number") {
      this.actions.insertPageNumber();
    } else if (act === "title-page") {
      this.actions.toggleTitlePage();
    } else if (act === "even-odd") {
      this.actions.toggleEvenOdd();
    } else if (act === "bullet-toggle") {
      this.actions.applyOutline({ type: "toggleBullet", symbol: this.recentBullets[0] ?? DEFAULT_BULLET });
    } else if (act === "numbering-toggle") {
      const latest = this.recentNumberings[0] ?? DEFAULT_NUMBERING;
      this.actions.applyOutline({ type: "toggleNumbering", ...latest });
    } else if (act === "bold" || act === "italic" || act === "underline" || act === "strike" || act === "clear" || act === "superscript" || act === "subscript" || act === "shading") {
      this.actions.applyFormat({ type: act });
    } else if (act === "enclosed") {
      const initial = this.actions.inspectEnclosed?.() ?? { text: "", shape: "circle", mode: "shrink", active: false };
      this.dialogs.enclosed.open(initial, (action) => {
        this.actions.applyEnclosed?.(action);
        this.sync();
      });
    } else if (act === "sort") {
      const info = this.actions.inspectSort?.() ?? { mode: "paragraphs", count: 0, columnCount: 1, activeColumn: 0 };
      this.dialogs.sort.open(info, (options) => {
        this.actions.applySort?.(options);
        this.sync();
      });
    } else if (act === "show-marks") {
      this.actions.toggleShowMarks?.();
    } else if (act === "selection-pane") {
      this.actions.toggleSelectionPane?.();
    } else if (act === "para-shading-toggle") {
      const current = this.actions.formatState().paraShading;
      const next =
        current && current !== "none" && normalizeColor(current) === normalizeColor(this.lastParaShading)
          ? "none"
          : this.lastParaShading;
      this.actions.applyShading?.(next);
    } else if (act === "align-left") {
      this.actions.applyFormat({ type: "align", value: "left" });
    } else if (act === "align-center") {
      this.actions.applyFormat({ type: "align", value: "center" });
    } else if (act === "align-right") {
      this.actions.applyFormat({ type: "align", value: "right" });
    } else if (act === "align-both") {
      this.actions.applyFormat({ type: "align", value: "both" });
    } else if (act === "indent-less") {
      this.actions.applyFormat({ type: "indentStep", value: -1 });
    } else if (act === "indent-more") {
      this.actions.applyFormat({ type: "indentStep", value: 1 });
    } else if (act === "find-open") {
      this.openFind();
    } else if (act === "find-replace") {
      this.openFind(true);
    } else if (act === "find-close") {
      this.closeFind();
    } else if (act === "find-next" || act === "find-prev") {
      this.runFind(act === "find-next" ? "next" : "prev");
    } else if (act === "replace-one" || act === "replace-all") {
      this.runReplace(act === "replace-all");
    } else if (act === "print") {
      this.actions.print();
    } else if (act === "size-up" || act === "size-down") {
      const current = this.actions.formatState().fontSizePt;
      const index = SIZES.findIndex((item) => item >= current);
      const at = index < 0 ? SIZES.length - 1 : index;
      const next = act === "size-up" ? SIZES[Math.min(SIZES.length - 1, at + 1)] : SIZES[Math.max(0, at - 1)];
      this.actions.applyFormat({ type: "fontSizePt", value: next });
    }
    this.sync();
  };

  private onDoubleClick = (event: MouseEvent): void => {
    if (this.readOnly) return;
    const el = event.target as HTMLElement;
    if (!el.closest("[data-act='format-painter']")) {
      return;
    }
    this.actions.startFormatPainter?.(true);
    this.sync();
  };

  private closeDrops(): void {
    this.el.querySelectorAll<HTMLElement>(".ho-word-drop.is-open").forEach((drop) => {
      drop.classList.remove("is-open");
      drop.querySelector("[data-drop-toggle][aria-expanded]")?.setAttribute("aria-expanded", "false");
      if (drop.hasAttribute("data-table-more")) {
        drop.querySelectorAll<HTMLElement>("[data-table-more-section][aria-expanded=true]").forEach((section) => {
          section.setAttribute("aria-expanded", "false");
          (section.nextElementSibling as HTMLElement).hidden = true;
        });
      }
      this.clearDropPosition(drop);
    });
  }

  private onRibbonScroll = (event: Event): void => {
    if (event.target instanceof Element && event.target.matches(".ho-word-ribbon-page")) {
      this.placeOpenMenus();
    }
  };

  private placeOpenMenus = (): void => {
    this.placeGallery();
    const open = this.el.querySelector<HTMLElement>(".ho-word-drop.is-open:not(:has(> [data-ribbon-gallery]))");
    if (open) this.placeOpenDrop(open);
  };

  private placeGallery = (): void => {
    const menu = this.el.querySelector<HTMLElement>(".ho-word-drop.is-open > [data-ribbon-gallery]");
    const anchor = menu?.parentElement?.querySelector("[data-drop-toggle]");
    if (!anchor || !menu) {
      return;
    }

    const rect = anchor.getBoundingClientRect();
    const viewportWidth = document.documentElement.clientWidth || window.innerWidth;
    if (rect.width && (rect.right <= 0 || rect.left >= viewportWidth)) {
      this.closeDrops();
      return;
    }

    const inset = 8;
    const gap = 4;
    const below = window.innerHeight - rect.bottom - gap - inset;
    const above = rect.top - gap - inset;
    menu.style.maxHeight = "";
    const size = menu.getBoundingClientRect();
    const openAbove = size.height > below && above > below;
    const height = Math.max(0, openAbove ? above : below);
    menu.style.maxHeight = `${height}px`;
    menu.style.left = `${Math.max(inset, Math.min(rect.left, viewportWidth - size.width - inset))}px`;
    menu.style.top = `${openAbove ? rect.top - gap - Math.min(size.height, height) : rect.bottom + gap}px`;
  };

  /** 窄屏工具栏会横向滚动，菜单改成相对屏幕定位，避免被裁掉。 */
  private placeOpenDrop(drop: HTMLElement): void {
    const menu = drop.querySelector<HTMLElement>(".ho-word-outline-menu, .ho-word-border-menu, .ho-word-palette");
    if (!menu) {
      return;
    }
    const panel = drop.closest(".ho-word-ribbon-page");
    const scrolls = panel && getComputedStyle(panel).overflowX === "auto";
    if (window.innerWidth > 900 && !scrolls && !drop.closest('.ho-word-table-layout, [data-page="picture"]')) {
      this.clearDropPosition(drop);
      return;
    }
    const anchor = drop.querySelector("[data-drop-toggle]") ?? drop;
    const rect = anchor.getBoundingClientRect();
    const viewportWidth = document.documentElement.clientWidth || window.innerWidth;
    if (rect.width && (rect.right <= 0 || rect.left >= viewportWidth)) {
      this.closeDrops();
      return;
    }
    menu.style.position = "fixed";
    menu.style.zIndex = "40";
    menu.style.maxHeight = "";
    const size = menu.getBoundingClientRect();
    const below = Math.max(0, window.innerHeight - rect.bottom - 12);
    const above = Math.max(0, rect.top - 12);
    const openAbove = size.height > below && above > below;
    const height = openAbove ? above : below;
    menu.style.maxHeight = `${height}px`;
    const width = size.width || 220;
    menu.style.left = `${Math.max(8, Math.min(rect.left, viewportWidth - width - 8))}px`;
    menu.style.top = `${openAbove ? rect.top - 4 - Math.min(size.height, height) : rect.bottom + 4}px`;
  }

  private clearDropPosition(drop: HTMLElement): void {
    const menu = drop.querySelector<HTMLElement>("[data-ribbon-gallery], .ho-word-outline-menu, .ho-word-border-menu, .ho-word-palette");
    if (!menu) {
      return;
    }
    menu.style.position = "";
    menu.style.left = "";
    menu.style.top = "";
    menu.style.zIndex = "";
    menu.style.maxHeight = "";
  }

  private runTableTool(button: HTMLButtonElement): void {
    if (button.disabled) return;
    const action = readTableAction(button);
    if (!action) return;
    this.closeDrops();
    this.actions.applyTableLayout?.(action);
    this.sync();
  }

  private preparePictureForm(drop: HTMLElement): void {
    const form = drop.querySelector<HTMLFormElement>(".ho-picture-form");
    if (!form) return;
    const state = this.actions.formatState();
    if (form.dataset.pictureForm === "description") {
      const text = form.elements.namedItem("text") as HTMLTextAreaElement;
      text.value = state.pictureDescription ?? "";
    } else {
      const crop = state.pictureAppearance?.crop ?? NO_CROP;
      for (const [side, value] of Object.entries(crop)) {
        const field = form.elements.namedItem(side) as HTMLInputElement;
        field.value = String(Number((value * 100).toFixed(2)));
      }
    }
  }

  private runPictureFormat(button: HTMLButtonElement): void {
    if (button.disabled) return;
    const action = readPictureFormatAction(button);
    if (!action) return;
    if (action.type === "crop" && !isPictureCrop(action.crop)) {
      this.showPictureFeedback(t("每个方向至少保留 5% 的图片。"));
      return;
    }
    this.closeDrops();
    this.actions.applyPictureAppearance?.(action);
    this.sync();
  }

  private onPictureFormSubmit = (event: Event): void => {
    const form = event.target as HTMLFormElement;
    if (!form.matches(".ho-picture-form")) return;
    event.preventDefault();
    const button = form.querySelector<HTMLButtonElement>("[data-picture-format]");
    if (button) this.runPictureFormat(button);
  };

  private async runPicturePixels(action: "compress" | "remove-background"): Promise<void> {
    this.showPictureFeedback(action === "compress" ? t("正在压缩图片…") : t("正在识别纯色背景…"));
    const changed = await this.actions.applyPicturePixels?.(action);
    const message = action === "compress"
      ? changed ? t("图片已压缩。") : t("当前图片无需压缩，或无法进一步缩小。")
      : changed ? t("已删除与图片边缘相连的纯色背景。") : t("未找到可移除的纯色背景。");
    this.showPictureFeedback(message);
  }

  showPictureFeedback(message: string): void {
    const status = this.el.querySelector<HTMLElement>("[data-picture-feedback]");
    if (!status) return;
    window.clearTimeout(this.pictureFeedbackTimer);
    status.textContent = message;
    status.hidden = false;
    this.pictureFeedbackTimer = window.setTimeout(() => { status.hidden = true; }, 3200);
  }

  private syncPictureAppearance(state: RibbonState): void {
    const url = state.pictureImageUrl;
    this.el.querySelectorAll<HTMLElement>("[data-picture-image-tool]").forEach((item) => {
      item.hidden = !url;
    });
    if (!url) return;
    const format = state.pictureAppearance ?? {};
    this.el.querySelectorAll<HTMLButtonElement>('[data-picture-format][aria-pressed]').forEach((button) => {
      const action = readPictureFormatAction(button);
      if (!action) return;
      const pressed = pictureFormatPressed(action, format);
      button.classList.toggle("is-on", pressed);
      button.setAttribute("aria-pressed", String(pressed));
      const img = button.querySelector("img");
      if (img && img.getAttribute("src") !== url) img.src = url;
    });
    this.el.querySelectorAll<HTMLButtonElement>('[data-picture-file]:not([data-picture-file="replace"])').forEach((button) => {
      button.disabled = !state.pictureCanEditPixels;
    });
  }

  private onTableFormSubmit = (event: Event): void => {
    const form = event.target as HTMLFormElement;
    if (!form.matches(".ho-table-form")) return;
    event.preventDefault();
    const button = form.querySelector<HTMLButtonElement>("[data-table-tool]");
    if (button) this.runTableTool(button);
  };

  private toggleTableMoreSection(button: HTMLButtonElement): void {
    const drop = button.closest<HTMLElement>("[data-table-more]");
    if (!drop || button.disabled) return;
    const opening = button.getAttribute("aria-expanded") !== "true";
    drop.querySelectorAll<HTMLButtonElement>("[data-table-more-section]").forEach((section) => {
      const expanded = opening && section === button;
      const panel = section.nextElementSibling as HTMLElement;
      section.setAttribute("aria-expanded", String(expanded));
      panel.hidden = !expanded;
      if (expanded) this.prepareTableForm(panel);
    });
    this.placeOpenDrop(drop);
  }

  private prepareTableForm(drop: HTMLElement): void {
    const form = drop.querySelector<HTMLFormElement>(".ho-table-form");
    const state = form && this.actions.formatState().tableLayout;
    if (!form || !state) return;
    const set = (name: string, value: string): void => {
      const control = form.elements.namedItem(name);
      if (control instanceof HTMLInputElement || control instanceof HTMLSelectElement) {
        control.value = value;
        control.dataset.initial = value;
      }
    };
    if (form.dataset.tableForm === "margins") {
      for (const [side, value] of Object.entries(state.margins)) set(side, cmText(value));
    } else if (form.dataset.tableForm === "split") {
      set("rows", String(state.splitRows));
      set("columns", String(state.splitColumns));
    } else if (form.dataset.tableForm === "formula") {
      set("operation", state.formula?.operation ?? "SUM");
      set("direction", state.formula?.direction ?? "ABOVE");
    } else {
      set("align", state.tableAlign);
      set("width", state.tableWidth ? cmText(state.tableWidth) : "");
      set("height", state.rowHeight || state.height ? cmText(state.rowHeight ?? state.height) : "");
      set("rule", state.rowHeightRule);
      set("wrap", state.floating ? "around" : "inline");
      set("wrapGap", cmText(state.gap));
      (form.elements.namedItem("wrap") as HTMLSelectElement).disabled = !state.canFloat;
      (form.elements.namedItem("wrapGap") as HTMLInputElement).disabled = !state.canFloat || !state.floating;
      set("rowBreak", state.allowSplit === undefined ? "" : state.allowSplit ? "allow" : "keep");
      const height = form.elements.namedItem("height") as HTMLInputElement;
      height.required = !(height.disabled = state.rowHeightRule === "auto");
    }
  }

  private syncTableLayout(state: TableLayoutState): void {
    this.el.querySelectorAll<HTMLButtonElement>(".ho-word-table-layout :is([data-table-tool], [data-table-availability])").forEach((button) => {
      const action = button.dataset.tableTool ?? button.dataset.tableAvailability ?? "";
      button.disabled = state.disabled.includes(action);
      if (!button.hasAttribute("aria-pressed")) return;
      const pressed = action === "gridlines" ? state.gridlines
        : action === "repeat-header" ? state.repeatHeader
        : action === "draw-table" || action === "erase-table" ? action === state.drawing
        : action === "direction:horizontal" ? state.verticalText === false
        : action === "direction:vertical" ? state.verticalText === true
        : action === `align:${state.horizontal}:${state.vertical}`;
      button.setAttribute("aria-pressed", String(pressed));
      button.classList.toggle("is-on", pressed);
    });
    this.el.querySelectorAll<HTMLInputElement>("[data-table-dimension]").forEach((input) => {
      const value = input.dataset.tableDimension === "height" ? state.height : state.width;
      if (input !== document.activeElement) {
        input.value = value ? cmText(value) : "";
        input.placeholder = value === undefined ? t("混合") : "";
      }
    });
  }

  private onChange = (event: Event): void => {
    const language = event.target;
    if (language instanceof HTMLSelectElement && language.hasAttribute("data-locale")) {
      const locale = supportedLocale(language.value);
      if (locale) this.actions.changeLocale?.(locale);
      return;
    }
    if (this.readOnly) return;
    const select = event.target as HTMLInputElement | HTMLSelectElement;
    const distance = select.dataset.bandDistance;
    if (distance === "header" || distance === "footer") {
      const before = select.value;
      select.blur();
      if (before.trim()) this.actions.bandTools?.distance(distance, cmToPx(Number(before)));
      this.sync();
      return;
    }
    if (select.hasAttribute("data-band-field")) {
      const field = select.value;
      select.value = "";
      select.blur();
      if (field === "PAGE" || field === "NUMPAGES" || field === "SECTIONPAGES") this.actions.bandTools?.field(field);
      this.sync();
      return;
    }
    const dimension = select.dataset.tableDimension;
    if (dimension === "width" || dimension === "height") {
      const value = Number(select.value);
      if (value > 0 && Number.isFinite(value)) {
        this.actions.applyTableLayout?.({ type: dimension, pixels: cmToPx(value) });
      }
      select.blur();
      this.sync();
      return;
    }
    if (select.matches('.ho-table-form [name="wrap"]')) {
      const gap = select.closest("form")!.querySelector<HTMLInputElement>('[name="wrapGap"]')!;
      gap.disabled = select.value !== "around";
      return;
    }
    if (select.matches('.ho-table-form [name="rule"]')) {
      const height = select.form?.querySelector<HTMLInputElement>('[name="height"]');
      if (height) height.required = !(height.disabled = select.value === "auto");
    }
    if (select.dataset.select === "font") {
      this.actions.applyFormat({ type: "fontFamily", value: select.value });
    }
    if (select.dataset.select === "size") {
      this.actions.applyFormat({ type: "fontSizePt", value: Number(select.value) });
    }
    if (select.dataset.borderSize) {
      this.actions.setBorderPen({ size: select.value });
    }
    const size = (event.target as HTMLElement).dataset.pictureSize;
    if (size === "width" || size === "height") {
      const width = Number(this.el.querySelector<HTMLInputElement>("[data-picture-size=width]")?.value);
      const height = Number(this.el.querySelector<HTMLInputElement>("[data-picture-size=height]")?.value);
      const lock = this.el.querySelector<HTMLInputElement>("[data-picture-lock]")?.checked !== false;
      this.actions.applyPictureSize(cmToPxSafe(width), cmToPxSafe(height), lock);
    }
    if ((event.target as HTMLElement).hasAttribute("data-picture-lock")) {
      const width = Number(this.el.querySelector<HTMLInputElement>("[data-picture-size=width]")?.value);
      const height = Number(this.el.querySelector<HTMLInputElement>("[data-picture-size=height]")?.value);
      const lock = (event.target as HTMLInputElement).checked;
      this.actions.applyPictureSize(cmToPxSafe(width), cmToPxSafe(height), lock);
    }
    this.sync();
  };

  private showPage(page: RibbonPage): void {
    this.page = page;
    this.el.querySelectorAll<HTMLElement>("[data-tab]").forEach((button) => {
      button.classList.toggle("is-on", button.dataset.tab === page);
    });
    this.el.querySelectorAll<HTMLElement>("[data-page]").forEach((panel) => {
      panel.hidden = this.readOnly || panel.dataset.page !== page;
    });
  }

  private syncBandTools(state: NonNullable<RibbonState["band"]>): void {
    const panel = this.el.querySelector<HTMLElement>("[data-page=band]")!;
    const disabled = {
      "edit-header": state.slot === "header",
      "edit-footer": state.slot === "footer",
      "band-previous": !state.previous,
      "band-next": !state.next,
      "band-link": !state.linkAvailable,
    };
    for (const [action, disabledValue] of Object.entries(disabled)) {
      panel.querySelector<HTMLButtonElement>('[data-act="' + action + '"]')!.disabled = disabledValue;
    }
    for (const [action, checked] of Object.entries({ "band-body": state.showBody, "band-link": state.linked })) {
      const button = panel.querySelector<HTMLButtonElement>('[data-act="' + action + '"]')!;
      button.classList.toggle("is-on", checked);
      button.setAttribute("aria-pressed", String(checked));
    }
    for (const slot of ["header", "footer"] as const) {
      const input = panel.querySelector<HTMLInputElement>('[data-band-distance="' + slot + '"]')!;
      if (document.activeElement !== input) input.value = cmText(slot === "header" ? state.headerDistance : state.footerDistance);
    }
  }

  private syncReview(hasDoc: boolean): void {
    const state = this.actions.reviewState?.();
    const enabled = {
      "word-count": hasDoc && !!this.actions.reviewStats,
      "delete-comment": !!state?.canDeleteComment,
      "previous-comment": !!state?.hasComments,
      "next-comment": !!state?.hasComments,
      "show-comments": !!state?.hasComments,
      "track-revisions": hasDoc && !!this.actions.toggleTrackRevisions,
      "previous-revision": !!state?.hasRevisions,
      "next-revision": !!state?.hasRevisions,
      "accept-revision": !!state?.canResolveRevision,
      "reject-revision": !!state?.canResolveRevision,
    };
    for (const [action, active] of Object.entries(enabled)) {
      const button = this.el.querySelector<HTMLButtonElement>(`[data-page=review] [data-act="${action}"]`);
      if (button) button.disabled = !active;
    }
    const visible = !!(state?.hasComments && state.commentsVisible);
    this.toggle("show-comments", visible);
    this.el.querySelector('[data-act="show-comments"]')?.setAttribute("aria-pressed", String(visible));
    const tracking = !!state?.trackingRevisions;
    this.toggle("track-revisions", tracking);
    const trackButton = this.el.querySelector<HTMLButtonElement>('[data-act="track-revisions"]');
    if (trackButton) {
      trackButton.setAttribute("aria-pressed", String(tracking));
      trackButton.title = tracking ? t("关闭修订") : t("开启修订");
    }
  }

  private openWordCount(): void {
    const stats = this.actions.reviewStats?.();
    const dialog = this.el.querySelector<HTMLDialogElement>(".ho-word-review-stats");
    if (!stats || !dialog || dialog.open) return;
    for (const key of REVIEW_STATS) {
      const value = dialog.querySelector(`[data-review-stat="${key}"]`);
      if (value) value.textContent = stats[key].toLocaleString(currentLocale());
    }
    dialog.showModal();
  }

  openFind(focusReplace = false): void {
    const bar = this.el.querySelector<HTMLElement>("[data-findbar]");
    if ((!focusReplace || this.readOnly) && this.actions.view) {
      if (bar && !bar.hidden) this.closeFind();
      this.actions.view.openNavigationSearch();
      return;
    }
    if (!bar) {
      return;
    }
    if (this.actions.view?.viewState().focusMode) this.actions.view.setFocusMode(false);
    bar.hidden = false;
    const input = this.el.querySelector<HTMLInputElement>(focusReplace ? "[data-replace]" : "[data-find]");
    input?.focus();
    input?.select();
  }

  private closeFind(): void {
    this.lastFindStatus = undefined;
    const bar = this.el.querySelector<HTMLElement>("[data-findbar]");
    if (bar) {
      bar.hidden = true;
    }
    const status = this.el.querySelector("[data-find-status]");
    if (status) {
      status.textContent = "";
    }
    this.actions.closeFind();
  }

  private onKeyDown = (event: KeyboardEvent): void => {
    const target = event.target as HTMLElement | null;
    if (event.key === "Enter" && target instanceof HTMLInputElement && target.dataset.tableDimension) {
      event.preventDefault();
      target.dispatchEvent(new Event("change", { bubbles: true }));
      return;
    }
    if (!target?.closest("[data-findbar]")) {
      return;
    }
    if (event.key === "Escape") {
      event.preventDefault();
      this.closeFind();
      return;
    }
    if (event.key === "Enter") {
      event.preventDefault();
      this.runFind(event.shiftKey ? "prev" : "next");
    }
  };

  private runFind(direction: "next" | "prev"): void {
    const query = this.findQuery();
    if (!query.text) {
      this.showFindStatus({ index: 0, total: 0 }, true);
      return;
    }
    const status = direction === "next" ? this.actions.findNext(query) : this.actions.findPrev(query);
    this.showFindStatus(status);
  }

  private runReplace(all: boolean): void {
    const query = this.findQuery();
    if (!query.text) {
      this.showFindStatus({ index: 0, total: 0 }, true);
      return;
    }
    const replacement = this.el.querySelector<HTMLInputElement>("[data-replace]")?.value ?? "";
    const status = all
      ? this.actions.replaceAllMatches(query, replacement)
      : this.actions.replaceMatch(query, replacement);
    this.showFindStatus(status);
  }

  private findQuery(): FindQuery {
    return {
      text: this.el.querySelector<HTMLInputElement>("[data-find]")?.value ?? "",
      matchCase: !!this.el.querySelector<HTMLInputElement>("[data-match-case]")?.checked,
    };
  }

  private showFindStatus(status: FindStatus, empty = false): void {
    this.lastFindStatus = { status, empty };
    const el = this.el.querySelector("[data-find-status]");
    if (!el) {
      return;
    }
    if (empty) {
      el.textContent = t("输入查找内容");
      return;
    }
    if (status.replaced != null && status.index === 0) {
      el.textContent = status.total ? t("已替换 {replaced} 处，还有 {total} 处", { replaced: status.replaced, total: status.total })
        : t("已替换 {replaced} 处", { replaced: status.replaced });
      return;
    }
    el.textContent = status.total ? `${status.index}/${status.total}` : t("未找到");
  }

  private toggle(act: string, on: boolean): void {
    this.el.querySelectorAll('[data-act="' + act + '"]').forEach((button) => {
      button.classList.toggle("is-on", on);
      if (button.hasAttribute("aria-pressed")) button.setAttribute("aria-pressed", String(on));
    });
  }

  private setDisabled(act: string, disabled: boolean): void {
    const button = this.el.querySelector<HTMLButtonElement>(`[data-act="${act}"]`);
    if (button) {
      button.disabled = disabled;
    }
  }

  private onTableGridHover = (event: Event): void => {
    const cell = (event.target as HTMLElement).closest<HTMLElement>("[data-table-rows]");
    const grid = this.el.querySelector<HTMLElement>(".ho-word-table-grid");
    if (!cell || !grid?.contains(cell)) {
      return;
    }
    const rows = Number(cell.dataset.tableRows);
    const cols = Number(cell.dataset.tableCols);
    paintTableGrid(grid, rows, cols);
    const label = this.el.querySelector("[data-table-size]");
    if (label) {
      label.textContent = t("{rows} × {cols} 表格", { rows, cols });
    }
  };

  private caseMarkup(): string {
    return `
      <div class="ho-word-drop ho-word-case-drop">
        <button type="button" class="ho-word-case-trigger" data-drop-toggle title="${t("更改大小写")}">${RibbonIcons.changeCase}${RibbonIcons.chevronDown}</button>
        <div class="ho-word-outline-menu ho-word-case-menu">
          <button type="button" data-case="sentence">${t("句首字母大写")}</button>
          <button type="button" data-case="lower">${t("小写")}</button>
          <button type="button" data-case="upper">${t("大写")}</button>
          <button type="button" data-case="title">${t("每个单词首字母大写")}</button>
          <button type="button" data-case="toggle">${t("切换大小写")}</button>
          <button type="button" data-case="halfwidth">${t("半角")}</button>
          <button type="button" data-case="fullwidth">${t("全角")}</button>
        </div>
      </div>
    `;
  }

  private asianLayoutMarkup(): string {
    return `
      <div class="ho-word-drop ho-word-asian-drop">
        <button type="button" class="ho-word-asian-trigger" data-drop-toggle title="${t("中文版式")}">${RibbonIcons.asianLayout}${RibbonIcons.chevronDown}</button>
        <div class="ho-word-outline-menu ho-word-asian-menu">
          <button type="button" data-asian-layout="tatechuyoko">${t("纵横混排...")}</button>
          <button type="button" data-asian-layout="combine">${t("合并字符...")}</button>
          <button type="button" data-asian-layout="twoInOne">${t("双行合一...")}</button>
          <button type="button" data-asian-layout="fitWidth">${t("调整宽度...")}</button>
          <div class="ho-word-border-split"></div>
          <button type="button" data-asian-layout="remove">${t("清除中文版式")}</button>
        </div>
      </div>
    `;
  }

  private paraShadingMarkup(): string {
    return `
      <div class="ho-word-drop ho-word-split ho-word-shading-drop">
        <button type="button" class="ho-word-color-cmd" data-act="para-shading-toggle" title="${t("底纹")}">${RibbonIcons.paraShading}<span data-swatch="para-shading"></span></button>
        <button type="button" class="ho-word-split-arrow" data-drop-toggle title="${t("底纹颜色")}">${RibbonIcons.chevronDown}</button>
        ${shadingColorPaletteMarkup()}
      </div>
    `;
  }

  private linkMarkup(): string {
    return `
      <div class="ho-word-drop">
        <button type="button" class="ho-word-big" data-drop-toggle title="${t("插入或修改超链接")}">${RibbonIcons.link}<span>${t("链接")}${RibbonIcons.chevronDown}</span></button>
        <div class="ho-word-outline-menu ho-word-link-menu">
          <label class="ho-word-link-row" data-keep-drop>
            <input data-link-url placeholder="${t("https:// 或 #书签")}" />
          </label>
          <button type="button" data-act="apply-link">${t("设置链接")}</button>
          <button type="button" data-act="clear-link">${t("取消链接")}</button>
        </div>
      </div>`;
  }

  private headerMarkup(): string {
    return `
      <div class="ho-word-drop">
        <button type="button" class="ho-word-big" data-drop-toggle title="${t("页眉")}">${RibbonIcons.header}<span>${t("页眉")}${RibbonIcons.chevronDown}</span></button>
        <div class="ho-word-outline-menu">
          <button type="button" data-act="edit-header">${t("编辑页眉")}</button>
          <div class="ho-word-border-split"></div>
          <button type="button" data-act="title-page">${t("首页不同")}</button>
          <button type="button" data-act="even-odd">${t("奇偶页不同")}</button>
        </div>
      </div>`;
  }

  private textBoxMarkup(): string {
    const panelId = `ho-word-textbox-options-${this.galleryId}`;
    return `<div class="ho-word-drop">
      <button type="button" class="ho-word-big ho-word-textbox-trigger" data-drop-toggle aria-expanded="false" aria-controls="${panelId}" title="${t("插入文本框")}">${RibbonIcons.textBox}<span>${t("文本框")}${RibbonIcons.chevronDown}</span></button>
      <div id="${panelId}" class="ho-word-outline-menu ho-word-textbox-menu" data-ribbon-gallery role="group" aria-label="${t("文本框方向")}">
        <button type="button" data-draw-textbox="horizontal">${RibbonIcons.textBox}<span>${t("绘制文本框")}</span></button>
        <button type="button" data-draw-textbox="vertical">${RibbonIcons.verticalTextBox}<span>${t("绘制竖排文本框")}</span></button>
      </div>
    </div>`;
  }

  private pictureWrapMarkup(): string {
    const items: Array<{ id: PictureWrap; label: string }> = [
      { id: "inline", label: "嵌入型" },
      { id: "square", label: "四周型" },
      { id: "tight", label: "紧密型" },
      { id: "through", label: "穿越型" },
      { id: "topBottom", label: "上下型" },
      { id: "behind", label: "衬于文字下方" },
      { id: "front", label: "浮于文字上方" },
    ];
    return `<div class="ho-word-drop">
      <button type="button" class="ho-word-big" data-drop-toggle title="${t("文字环绕")}">${RibbonIcons.wrap}<span>${t("环绕文字")}</span></button>
      <div class="ho-word-outline-menu">
        ${items.map((item) => `<button type="button" data-picture-wrap="${item.id}">${t(item.label)}</button>`).join("")}
      </div>
    </div>`;
  }

  private picturePlaceMarkup(): string {
    const places: PicturePlace[] = [
      "top-left",
      "top-center",
      "top-right",
      "middle-left",
      "middle-center",
      "middle-right",
      "bottom-left",
      "bottom-center",
      "bottom-right",
    ];
    return `<div class="ho-word-drop">
      <button type="button" class="ho-word-big" data-drop-toggle title="${t("位置")}">${RibbonIcons.position}<span>${t("位置")}</span></button>
      <div class="ho-word-outline-menu ho-word-picture-places">
        <div class="ho-word-picture-place-grid">
          ${places.map((place) => `<button type="button" data-picture-place="${place}" title="${placeLabel(place)}"></button>`).join("")}
        </div>
      </div>
    </div>`;
  }

  private pictureArrangeMarkup(): string {
    return `<div class="ho-word-drop">
      <button type="button" class="ho-word-big" data-drop-toggle aria-expanded="false" title="${t("层次、对齐与旋转")}">${RibbonIcons.alignObjects}<span>${t("排列")}${RibbonIcons.chevronDown}</span></button>
      <div class="ho-word-outline-menu ho-picture-menu ho-picture-arrange">
        <div class="ho-picture-arrange-grid">
          <section aria-label="${t("层次和旋转")}">
            <div>${t("层次")}</div>
            <button type="button" data-picture-layer="bringForward">${t("上移一层")}</button>
            <button type="button" data-picture-layer="bringToFront">${t("置于顶层")}</button>
            <button type="button" data-picture-layer="sendBackward">${t("下移一层")}</button>
            <button type="button" data-picture-layer="sendToBack">${t("置于底层")}</button>
            <button type="button" data-picture-layer="inFrontOfText">${t("浮于文字上方")}</button>
            <button type="button" data-picture-layer="behindText">${t("衬于文字下方")}</button>
            <div>${t("旋转与翻转")}</div>
            <button type="button" data-picture-rotate="rotate90">${t("向右旋转 90°")}</button>
            <button type="button" data-picture-rotate="rotate-90">${t("向左旋转 90°")}</button>
            <button type="button" data-picture-rotate="flipV">${t("垂直翻转")}</button>
            <button type="button" data-picture-rotate="flipH">${t("水平翻转")}</button>
            <button type="button" data-picture-rotate="reset">${t("重置旋转与翻转")}</button>
          </section>
          <section aria-label="${t("对齐和分布")}">
            <div>${t("对齐与分布")}</div>
            <button type="button" data-picture-align="left">${t("左对齐")}</button>
            <button type="button" data-picture-align="center">${t("水平居中")}</button>
            <button type="button" data-picture-align="right">${t("右对齐")}</button>
            <button type="button" data-picture-align="top">${t("顶端对齐")}</button>
            <button type="button" data-picture-align="middle">${t("垂直居中")}</button>
            <button type="button" data-picture-align="bottom">${t("底端对齐")}</button>
            <button type="button" data-picture-distribute="distributeH">${t("横向分布")}</button>
            <button type="button" data-picture-distribute="distributeV">${t("纵向分布")}</button>
            <div>${t("参照位置")}</div>
            <button type="button" data-align-ref="page">${t("对齐页面")}</button>
            <button type="button" data-align-ref="margin">${t("对齐页边距")}</button>
          </section>
        </div>
      </div>
    </div>`;
  }

  private syncBullets(state: RibbonState): void {
    const active = state.bulletGlyph;
    this.toggle("bullet-toggle", active != null);
    this.el.querySelector<HTMLElement>(".ho-word-outline-drop > [data-drop-toggle]")?.classList.toggle(
      "is-on",
      !active && !state.numberingFormat && state.listLevel != null,
    );
    const recentHost = this.el.querySelector<HTMLElement>("[data-bullet-recent]");
    if (recentHost) {
      recentHost.innerHTML = this.recentBullets
        .map((glyph) => bulletTileMarkup(glyph, active === glyph))
        .join("");
    }
    this.el.querySelectorAll<HTMLElement>("[data-bullet-library] [data-bullet-symbol]").forEach((button) => {
      button.classList.toggle("is-on", button.dataset.bulletSymbol === active);
    });
    this.el.querySelector<HTMLElement>("[data-bullet-library] [data-outline='clear']")?.classList.toggle(
      "is-on",
      state.listLevel == null && active == null,
    );
    const docWrap = this.el.querySelector<HTMLElement>("[data-bullet-doc-wrap]");
    const docHost = this.el.querySelector<HTMLElement>("[data-bullet-doc]");
    const docGlyphs = state.documentBullets ?? [];
    if (docWrap && docHost) {
      docWrap.hidden = docGlyphs.length === 0;
      docHost.innerHTML = docGlyphs.map((glyph) => bulletTileMarkup(glyph, active === glyph)).join("");
    }
  }

  private rememberBullet(symbol: string): string {
    const glyph = symbol.trim() || DEFAULT_BULLET;
    this.recentBullets = [glyph, ...this.recentBullets.filter((item) => item !== glyph)].slice(0, 6);
    return glyph;
  }

  private bulletMarkup(): string {
    const library = PRESET_BULLETS.map((glyph) => bulletTileMarkup(glyph, false)).join("");
    return `
      <div class="ho-word-drop ho-word-split ho-word-bullet-drop">
        <button type="button" data-act="bullet-toggle" title="${t("项目符号")}">${RibbonIcons.bullet}</button>
        <button type="button" class="ho-word-split-arrow" data-drop-toggle title="${t("项目符号库")}">${RibbonIcons.chevronDown}</button>
        <div class="ho-word-outline-menu ho-word-bullet-menu">
          <div class="ho-word-bullet-section">
            <div class="ho-word-bullet-title">${t("最近使用过的项目符号")}</div>
            <div class="ho-word-bullet-grid" data-bullet-recent>${bulletTileMarkup(DEFAULT_BULLET, false)}</div>
          </div>
          <div class="ho-word-border-split"></div>
          <div class="ho-word-bullet-section">
            <div class="ho-word-bullet-title">${t("项目符号库")}</div>
            <div class="ho-word-bullet-grid" data-bullet-library>
              <button type="button" class="ho-word-bullet-tile ho-word-bullet-none" data-outline="clear" title="${t("无")}">${t("无")}</button>
              ${library}
            </div>
          </div>
          <div class="ho-word-bullet-doc" data-bullet-doc-wrap hidden>
            <div class="ho-word-border-split"></div>
            <div class="ho-word-bullet-section">
              <div class="ho-word-bullet-title">${t("文档项目符号")}</div>
              <div class="ho-word-bullet-grid" data-bullet-doc></div>
            </div>
          </div>
          <div class="ho-word-border-split"></div>
          <button type="button" data-bullet-custom="1">${t("定义新项目符号...")}</button>
        </div>
      </div>
    `;
  }

  private syncNumberings(state: RibbonState): void {
    const active = state.numberingFormat;
    const activeKey = active ? numberingPresetKey(active) : undefined;
    this.toggle("numbering-toggle", active != null);
    const recentHost = this.el.querySelector<HTMLElement>("[data-num-recent]");
    if (recentHost) {
      recentHost.innerHTML = this.recentNumberings
        .map((preset) => numberingCardMarkup(preset, numberingPresetKey(preset) === activeKey))
        .join("");
    }
    this.el.querySelectorAll<HTMLElement>("[data-num-library] [data-num-fmt]").forEach((button) => {
      const key = numberingPresetKey({
        numFmt: button.dataset.numFmt,
        lvlText: button.dataset.numText,
        start: Number(button.dataset.numStart ?? "1") || 1,
      });
      button.classList.toggle("is-on", key === activeKey);
    });
    this.el.querySelector<HTMLElement>("[data-num-library] [data-outline='clear']")?.classList.toggle(
      "is-on",
      state.listLevel == null && active == null,
    );
    const docWrap = this.el.querySelector<HTMLElement>("[data-num-doc-wrap]");
    const docHost = this.el.querySelector<HTMLElement>("[data-num-doc]");
    const docPresets = state.documentNumberings ?? [];
    if (docWrap && docHost) {
      docWrap.hidden = docPresets.length === 0;
      docHost.innerHTML = docPresets
        .map((preset) => numberingCardMarkup(preset, numberingPresetKey(preset) === activeKey))
        .join("");
    }
  }

  private rememberNumbering(preset: NumberingPreset): NumberingPreset {
    const normalized: NumberingPreset = {
      numFmt: preset.numFmt || DEFAULT_NUMBERING.numFmt,
      lvlText: preset.lvlText || DEFAULT_NUMBERING.lvlText,
      start: Math.max(1, Math.trunc(preset.start || 1)),
    };
    const key = numberingPresetKey(normalized);
    this.recentNumberings = [
      normalized,
      ...this.recentNumberings.filter((item) => numberingPresetKey(item) !== key),
    ].slice(0, 6);
    return normalized;
  }

  private numberingMarkup(): string {
    const library = PRESET_NUMBERINGS.map((preset) => numberingCardMarkup(preset, false)).join("");
    return `
      <div class="ho-word-drop ho-word-split ho-word-numbering-drop">
        <button type="button" data-act="numbering-toggle" title="${t("编号")}">${RibbonIcons.numbering}</button>
        <button type="button" class="ho-word-split-arrow" data-drop-toggle title="${t("编号库")}">${RibbonIcons.chevronDown}</button>
        <div class="ho-word-outline-menu ho-word-numbering-menu">
          <div class="ho-word-bullet-section">
            <div class="ho-word-bullet-title">${t("最近使用过的编号格式")}</div>
            <div class="ho-word-numbering-grid" data-num-recent>${numberingCardMarkup(DEFAULT_NUMBERING, false)}</div>
          </div>
          <div class="ho-word-border-split"></div>
          <div class="ho-word-bullet-section">
            <div class="ho-word-bullet-title">${t("编号库")}</div>
            <div class="ho-word-numbering-grid" data-num-library>
              <button type="button" class="ho-word-numbering-card-btn ho-word-numbering-none" data-outline="clear" title="${t("无")}">${t("无")}</button>
              ${library}
            </div>
          </div>
          <div class="ho-word-num-doc" data-num-doc-wrap hidden>
            <div class="ho-word-border-split"></div>
            <div class="ho-word-bullet-section">
              <div class="ho-word-bullet-title">${t("文档编号格式")}</div>
              <div class="ho-word-numbering-grid" data-num-doc></div>
            </div>
          </div>
          <div class="ho-word-border-split"></div>
          <button type="button" data-num-custom="1">${t("定义新的编号格式...")}</button>
        </div>
      </div>
    `;
  }

  private syncMultilevel(state: RibbonState): void {
    const currentWrap = this.el.querySelector<HTMLElement>("[data-ml-current-wrap]");
    const currentHost = this.el.querySelector<HTMLElement>("[data-ml-current]");
    if (currentWrap && currentHost) {
      const rows = state.currentList;
      currentWrap.hidden = !rows?.length;
      currentHost.innerHTML = rows?.length ? multilevelRowsCardMarkup(rows, true) : "";
    }
    this.el.querySelectorAll<HTMLElement>("[data-ml-library] [data-ml-preset]").forEach((button) => {
      button.classList.toggle("is-on", button.dataset.mlPreset === state.multilevelId);
    });
    this.el.querySelector<HTMLElement>("[data-ml-library] [data-outline='clear']")?.classList.toggle(
      "is-on",
      state.listLevel == null,
    );
  }

  private outlineMarkup(): string {
    const library = PRESET_MULTILEVELS.map((preset) => multilevelPresetCardMarkup(preset, false)).join("");
    const levelButtons = Array.from({ length: 9 }, (_, ilvl) => {
      return `<button type="button" class="ho-word-ml-level-chip" data-outline="level" data-ilvl="${ilvl}" title="${t("{level} 级", { level: ilvl + 1 })}">${ilvl + 1}</button>`;
    }).join("");
    return `
      <div class="ho-word-drop ho-word-outline-drop">
        <button type="button" class="ho-word-ml-trigger" data-drop-toggle title="${t("多级列表。Tab 降低一级，Shift+Tab 提升一级")}">${RibbonIcons.list}${RibbonIcons.chevronDown}</button>
        <div class="ho-word-outline-menu ho-word-multilevel-menu">
          <div class="ho-word-ml-current-wrap" data-ml-current-wrap hidden>
            <div class="ho-word-bullet-section">
              <div class="ho-word-bullet-title">${t("当前列表")}</div>
              <div class="ho-word-numbering-grid" data-ml-current></div>
            </div>
            <div class="ho-word-border-split"></div>
          </div>
          <div class="ho-word-bullet-section">
            <div class="ho-word-bullet-title">${t("列表库")}</div>
            <div class="ho-word-numbering-grid" data-ml-library>
              <button type="button" class="ho-word-numbering-card-btn ho-word-numbering-none" data-outline="clear" title="${t("无")}">${t("无")}</button>
              ${library}
            </div>
          </div>
          <div class="ho-word-border-split"></div>
          <div class="ho-word-bullet-section">
            <div class="ho-word-bullet-title">${t("更改列表级别")}</div>
            <div class="ho-word-ml-level-row">${levelButtons}</div>
          </div>
          <button type="button" data-outline="promote">${t("提升一级")}</button>
          <button type="button" data-outline="demote">${t("降低一级")}</button>
          <div class="ho-word-border-split"></div>
          <button type="button" data-ml-custom="list">${t("定义新的多级列表...")}</button>
          <button type="button" data-ml-custom="style">${t("定义新的列表样式...")}</button>
        </div>
      </div>
    `;
  }

  private markup(): string {
    return `
      <div class="ho-word-ribbon-title">
        <div class="ho-word-tabs">
          <button type="button" data-tab="home" class="is-on">${t("开始")}</button>
          <button type="button" data-tab="insert">${t("插入")}</button>
          <button type="button" data-tab="layout">${t("布局")}</button>
          <button type="button" data-tab="references">${t("引用")}</button>
          <button type="button" data-tab="review">${t("审阅")}</button>
          <button type="button" data-tab="view">${t("视图")}</button>
          <button type="button" data-tab="table" hidden>${t("表格布局")}</button>
          <button type="button" data-tab="picture" hidden>${t("图片工具")}</button>
          <button type="button" data-tab="band" hidden>${t("页眉页脚")}</button>
        </div>
        <div class="ho-word-reading-tools" hidden>
          <strong>${RibbonIcons.eyeOpen}${t("浏览模式")}</strong>
          <button type="button" data-reading="edit" title="${t("返回编辑")}" aria-label="${t("返回编辑")}">${RibbonIcons.edit}</button>
          <button type="button" data-reading="navigation" aria-pressed="false" title="${t("导航窗格")}" aria-label="${t("导航窗格")}">${RibbonIcons.navigation}</button>
          <button type="button" data-reading="find" title="${t("查找")}" aria-label="${t("查找")}">${RibbonIcons.find}</button>
          <button type="button" data-reading="copy" title="${t("复制")}" aria-label="${t("复制")}">${RibbonIcons.copy}</button>
          <button type="button" data-reading="page" aria-pressed="false" title="${t("单页")}" aria-label="${t("单页")}">${RibbonIcons.page}</button>
          <button type="button" data-reading="width" aria-pressed="false" title="${t("页宽")}" aria-label="${t("页宽")}">${RibbonIcons.width}</button>
        </div>
        <div class="ho-word-qat">
          <button type="button" data-top-bar-control="undo" data-act="undo" title="${t("撤销 (Ctrl+Z)")}" aria-label="${t("撤销")}">${RibbonIcons.undo}</button>
          <button type="button" data-top-bar-control="redo" data-act="redo" title="${t("重做 (Ctrl+Y)")}" aria-label="${t("重做")}">${RibbonIcons.redo}</button>
          <span class="ho-word-qat-split"></span>
          <button type="button" data-top-bar-control="new" data-act="new" title="${t("新建")}" aria-label="${t("新建")}">${RibbonIcons.new}</button>
          <button type="button" data-top-bar-control="open" data-act="open" title="${t("打开")}" aria-label="${t("打开")}">${RibbonIcons.open}</button>
          ${this.actions.showDemos ? `<div class="ho-word-drop ho-word-demo-drop">
            <button type="button" data-drop-toggle aria-expanded="false" aria-controls="ho-word-demo-menu-${this.galleryId}" title="${t("示例")}" aria-label="${t("示例")}">${RibbonIcons.demo}${RibbonIcons.chevronDown}</button>
            <nav class="ho-word-outline-menu ho-word-demo-menu" id="ho-word-demo-menu-${this.galleryId}" aria-label="${t("在新标签页打开示例")}">
              ${DEMO_DOCUMENTS.map(({ id, title }) => `<a href="?demo=${id}&amp;lang=${currentLocale()}" target="_blank" rel="noopener">${t(title)}</a>`).join("")}
            </nav>
          </div>` : ""}
          <button type="button" data-top-bar-control="save" data-act="save" title="${t("保存")}" aria-label="${t("保存")}">${RibbonIcons.save}</button>
          <div class="ho-word-drop ho-word-save-as" data-top-bar-control="saveAs">
            <button type="button" data-drop-toggle aria-expanded="false" aria-controls="save-as-${this.galleryId}" aria-label="${t("另存为")}" title="${t("另存为")}">${RibbonIcons.chevronDown}</button>
            <div class="ho-word-outline-menu ho-word-demo-menu" id="save-as-${this.galleryId}">
              ${this.actions.writeOriginal ? `<button type="button" data-act="write-original" hidden>${t("写回原文件…")}</button>` : ""}
              <button type="button" data-act="save-docx">${t("另存为")} DOCX</button>
              <button type="button" data-act="save-doc">${t("另存为")} DOC (97–2003)</button>
            </div>
          </div>
          <span class="ho-word-qat-split"></span>
          <button type="button" data-top-bar-control="print" data-act="print" title="${t("打印 (Ctrl+P)")}" aria-label="${t("打印")}">${RibbonIcons.print}</button>
          ${this.actions.changeLocale ? `<label data-top-bar-control="locale">
            ${RibbonIcons.locale}
            <select data-locale aria-label="${t("界面语言")}" title="${t("界面语言")}">
              <option value="zh-CN" lang="zh-CN" ${currentLocale() === "zh-CN" ? "selected" : ""}>简体中文</option>
              <option value="en" lang="en" ${currentLocale() === "en" ? "selected" : ""}>English</option>
            </select>
          </label>` : ""}
        </div>
        <div class="ho-word-caption" data-caption>${t("空文档")}</div>
      </div>
      <div class="ho-word-ribbon-page" data-page="home">
        <section class="ho-word-group" role="group" aria-label="${t("剪贴板")}">
          <div class="ho-word-group-body ho-word-clip">
            <button type="button" class="ho-word-big" data-act="paste" title="${t("粘贴 (Ctrl+V)")}">${RibbonIcons.paste}<span>${t("粘贴")}</span></button>
            <div class="ho-word-stack">
              <button type="button" data-act="cut" title="${t("剪切 (Ctrl+X)")}">${RibbonIcons.cut}<span>${t("剪切")}</span></button>
              <button type="button" data-act="copy" title="${t("复制 (Ctrl+C)")}">${RibbonIcons.copy}<span>${t("复制")}</span></button>
              <button type="button" data-act="format-painter" title="${t("格式刷：单击刷一次，双击连续刷 (Ctrl+Shift+C / Ctrl+Shift+V)")}">${RibbonIcons.formatPainter}<span>${t("格式刷")}</span></button>
            </div>
          </div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("字体")}">
          <div class="ho-word-group-body ho-word-font">
            <div class="ho-word-row">
              <select data-select="font" title="${t("字体")}">${fontSelectMarkup()}</select>
              <select data-select="size">${SIZES.map((size) => `<option value="${size}">${size}</option>`).join("")}</select>
              ${iconButton("size-up", t("增大字号"), RibbonIcons.growFont)}
              ${iconButton("size-down", t("减小字号"), RibbonIcons.shrinkFont)}
              ${this.caseMarkup()}
              <button type="button" data-act="clear" title="${t("清除所有格式")}">${RibbonIcons.clearFormat}</button>
            </div>
            <div class="ho-word-row">
              ${iconButton("bold", t("加粗 (Ctrl+B)"), RibbonIcons.bold)}
              ${iconButton("italic", t("倾斜 (Ctrl+I)"), RibbonIcons.italic)}
              ${iconButton("underline", t("下划线 (Ctrl+U)"), RibbonIcons.underline)}
              ${iconButton("strike", t("删除线"), RibbonIcons.strike)}
              ${iconButton("subscript", t("下标"), RibbonIcons.subscript)}
              ${iconButton("superscript", t("上标"), RibbonIcons.superscript)}
              <div class="ho-word-drop">
                <button type="button" class="ho-word-color-cmd" data-drop-toggle title="${t("突出显示")}">${RibbonIcons.highlight}<span data-swatch="highlight"></span></button>
                <div class="ho-word-palette ho-word-palette-fill">
                  <button type="button" data-fill="none" class="ho-word-palette-none">${t("无颜色")}</button>
                  ${HIGHLIGHTS.map((fill) => `<button type="button" data-fill="${fill}" style="background:${fill}"></button>`).join("")}
                  ${moreColors("fill")}
                </div>
              </div>
              <div class="ho-word-drop">
                <button type="button" class="ho-word-color-cmd" data-drop-toggle title="${t("字体颜色")}">${RibbonIcons.fontColor}<span data-swatch="color"></span></button>
                ${textColorPaletteMarkup()}
              </div>
              <button type="button" data-act="shading" title="${t("字符底纹")}">${RibbonIcons.charShading}</button>
              <button type="button" data-act="enclosed" title="${t("带圈字符")}">${RibbonIcons.enclosedChar}</button>
            </div>
          </div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("段落")}">
          <div class="ho-word-group-body ho-word-para">
            <div class="ho-word-row">
              ${this.bulletMarkup()}
              ${this.numberingMarkup()}
              ${this.outlineMarkup()}
              ${iconButton("indent-less", t("减少缩进"), RibbonIcons.indentLess)}
              ${iconButton("indent-more", t("增加缩进"), RibbonIcons.indentMore)}
              <div class="ho-word-drop">
                <button type="button" data-drop-toggle title="${t("首行和悬挂缩进")}">${RibbonIcons.firstLine}</button>
                <div class="ho-word-outline-menu">
                  <button type="button" data-indent="none">${t("无首行缩进")}</button>
                  <button type="button" data-indent="first2">${t("首行 2 字")}</button>
                  <button type="button" data-indent="hang2">${t("悬挂 2 字")}</button>
                </div>
              </div>
              ${this.asianLayoutMarkup()}
              ${iconButton("sort", t("排序"), RibbonIcons.sort)}
              ${iconButton("show-marks", t("显示/隐藏编辑标记"), RibbonIcons.showMarks)}
            </div>
            <div class="ho-word-row">
              ${iconButton("align-left", t("左对齐"), RibbonIcons.alignLeft)}
              ${iconButton("align-center", t("居中"), RibbonIcons.alignCenter)}
              ${iconButton("align-right", t("右对齐"), RibbonIcons.alignRight)}
              ${iconButton("align-both", t("两端对齐"), RibbonIcons.alignBoth)}
              <div class="ho-word-drop">
                <button type="button" data-drop-toggle title="${t("行距和段距")}">${RibbonIcons.spacing}</button>
                <div class="ho-word-outline-menu">
                  <button type="button" data-spacing="1">1.0</button>
                  <button type="button" data-spacing="1.15">1.15</button>
                  <button type="button" data-spacing="1.5">1.5</button>
                  <button type="button" data-spacing="2">2.0</button>
                  <button type="button" data-spacing="exact28">${t("固定 28 磅")}</button>
                  <div class="ho-word-border-split"></div>
                  <button type="button" data-gap="0">${t("段距 0")}</button>
                  <button type="button" data-gap="before6">${t("段前 6 磅")}</button>
                  <button type="button" data-gap="after6">${t("段后 6 磅")}</button>
                  <button type="button" data-gap="after8">${t("段后 8 磅")}</button>
                  <button type="button" data-gap="both6">${t("段前段后 6 磅")}</button>
                </div>
              </div>
              ${this.paraShadingMarkup()}
              ${this.borders.markup()}
            </div>
          </div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("样式")}">
          <div class="ho-word-group-body">${styleGalleryMarkup(`ho-word-style-gallery-${this.galleryId}`)}</div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("编辑")}">
          <div class="ho-word-group-body ho-word-edit">
            <button type="button" data-act="find-open" title="${t("查找 (Ctrl+F)")}">${RibbonIcons.find}<span>${t("查找")}</span></button>
            <button type="button" data-act="find-replace" title="${t("替换 (Ctrl+H)")}">${RibbonIcons.replace}<span>${t("替换")}</span></button>
            <button type="button" data-act="selection-pane" title="${t("选择窗格")}">${RibbonIcons.selectionPane}<span>${t("选择窗格")}</span></button>
          </div>
        </section>
      </div>
      <div class="ho-word-ribbon-page" data-page="insert" hidden>
        <section class="ho-word-group" role="group" aria-label="${t("页面")}">
          <div class="ho-word-group-body ho-word-insert">
            ${coverGalleryMarkup(`ho-word-cover-gallery-${this.galleryId}`)}
            <button type="button" class="ho-word-big" data-act="insert-blank-page" title="${t("在光标处插入一页空白")}">${RibbonIcons.blankPage}<span>${t("空白页")}</span></button>
            <button type="button" class="ho-word-big" data-act="insert-page-break" title="${t("从这里另起一页")}">${RibbonIcons.pageBreak}<span>${t("分页符")}</span></button>
          </div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("表格")}">
          <div class="ho-word-group-body ho-word-insert">
            ${tableGridMarkup()}
          </div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("插图")}">
          <div class="ho-word-group-body ho-word-insert">
            <button type="button" class="ho-word-big" data-act="insert-picture" title="${t("插入图片")}">${RibbonIcons.picture}<span>${t("图片")}</span></button>
          </div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("链接")}">
          <div class="ho-word-group-body ho-word-insert">
            ${this.linkMarkup()}
          </div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("批注")}">
          <div class="ho-word-group-body ho-word-insert">
            <button type="button" class="ho-word-big" data-act="new-comment" title="${t("新建批注")}">${RibbonIcons.comment}<span>${t("批注")}</span></button>
          </div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("页眉和页脚")}">
          <div class="ho-word-group-body ho-word-insert">
            ${this.headerMarkup()}
            <button type="button" class="ho-word-big" data-act="edit-footer" title="${t("编辑页脚")}">${RibbonIcons.footer}<span>${t("页脚")}</span></button>
            <button type="button" class="ho-word-big" data-act="page-number" title="${t("在页眉或页脚插入页码")}">${RibbonIcons.pageNumber}<span>${t("页码")}</span></button>
          </div>
        </section>
        <section class="ho-word-group" role="group" aria-label="${t("文本")}">
          <div class="ho-word-group-body ho-word-insert">${this.textBoxMarkup()}</div>
        </section>
      </div>
      ${layoutMarkup()}
      ${referenceMarkup()}
      ${reviewMarkup()}
      ${viewMarkup()}
      ${wordCountMarkup()}
      <div class="ho-word-ribbon-page ho-word-band-page" data-page="band" hidden>
        <section class="ho-word-group ho-word-band-group" aria-label="${t("页眉页脚导航")}">
          <button type="button" data-act="edit-header">${t("转至页眉")}</button>
          <button type="button" data-act="edit-footer">${t("转至页脚")}</button>
          <button type="button" data-act="band-previous">${t("上一节")}</button>
          <button type="button" data-act="band-next">${t("下一节")}</button>
        </section>
        <section class="ho-word-group ho-word-band-group" aria-label="${t("插入页眉页脚内容")}">
          <button type="button" data-act="band-page-number">${t("页码")}</button>
          <button type="button" data-act="band-date">${t("日期和时间")}</button>
          <button type="button" data-act="insert-picture">${t("图片")}</button>
          <select data-band-field aria-label="${t("插入域")}">
            <option value="">${t("插入域")}</option>
            <option value="PAGE">${t("当前页码")}</option>
            <option value="NUMPAGES">${t("文档总页数")}</option>
            <option value="SECTIONPAGES">${t("本节总页数")}</option>
          </select>
        </section>
        <section class="ho-word-group ho-word-band-group" aria-label="${t("节与页面选项")}">
          <button type="button" data-act="title-page" aria-pressed="false">${t("首页不同")}</button>
          <button type="button" data-act="even-odd" aria-pressed="false">${t("奇偶页不同")}</button>
          <button type="button" data-act="band-link" aria-pressed="false">${t("链接到上一节")}</button>
          <button type="button" data-act="band-body" aria-pressed="true">${t("显示正文")}</button>
        </section>
        <section class="ho-word-group ho-word-band-distances" aria-label="${t("页眉页脚位置")}">
          <label>${t("页眉距顶端")} <input data-band-distance="header" type="number" min="0" step="0.05"> ${t("厘米")}</label>
          <label>${t("页脚距底端")} <input data-band-distance="footer" type="number" min="0" step="0.05"> ${t("厘米")}</label>
        </section>
        <section class="ho-word-band-close">
          <button type="button" data-act="band-close" title="${t("退出页眉页脚编辑 (Esc)")}">${t("关闭页眉页脚")}</button>
        </section>
      </div>
      <div class="ho-word-ribbon-page ho-picture-page" data-page="picture" hidden>
        ${textBoxToolsMarkup()}
        ${pictureAdjustmentMarkup()}
        ${pictureStylesMarkup()}
        <section class="ho-word-group ho-picture-group" role="group" aria-label="${t("排列")}">
          <div class="ho-word-group-body ho-word-insert ho-picture-position-tools">
            ${this.picturePlaceMarkup()}
            ${this.pictureWrapMarkup()}
            ${this.pictureArrangeMarkup()}
            <button type="button" class="ho-word-big" data-act="selection-pane" title="${t("选择窗格")}">${RibbonIcons.selectionPane}<span>${t("选择窗格")}</span></button>
          </div>
        </section>
        <section class="ho-word-group ho-picture-group" role="group" aria-label="${t("大小")}">
          <div class="ho-word-group-body">
            ${pictureCropMarkup()}
            <div class="ho-word-picture-size">
              <label>${t("宽度")}<input type="number" min="0.2" step="0.01" data-picture-size="width" aria-label="${t("宽度（厘米）")}" /><span>cm</span></label>
              <label>${t("高度")}<input type="number" min="0.2" step="0.01" data-picture-size="height" aria-label="${t("高度（厘米）")}" /><span>cm</span></label>
              <label class="ho-word-picture-lock"><input type="checkbox" data-picture-lock checked />${t("锁定纵横比")}</label>
            </div>
          </div>
        </section>
      </div>
      <div class="ho-picture-feedback" data-picture-feedback role="status" hidden></div>
      ${tableLayoutMarkup(this.borders.markup())}
      <div class="ho-word-findbar" data-findbar hidden>
        <input type="text" data-find placeholder="${t("查找")}" />
        <input type="text" data-replace placeholder="${t("替换为")}" />
        <label><input type="checkbox" data-match-case />${t("区分大小写")}</label>
        <button type="button" data-act="find-prev" title="${t("上一个 (Shift+Enter)")}">${t("上一个")}</button>
        <button type="button" data-act="find-next" title="${t("下一个 (Enter)")}">${t("下一个")}</button>
        <button type="button" data-act="replace-one">${t("替换")}</button>
        <button type="button" data-act="replace-all">${t("全部替换")}</button>
        <span data-find-status></span>
        <button type="button" data-act="find-close" title="${t("关闭 (Esc)")}">${t("关闭")}</button>
      </div>
    `;
  }
}

function moreColors(kind: "text" | "fill"): string {
  return `<button type="button" data-custom-color="${kind}" class="ho-word-palette-more">${RibbonIcons.palette}${t("更多颜色...")}</button>`;
}

function createDialogs(overlayHost: HTMLElement) {
  return {
    asian: new AsianLayoutDialog(overlayHost),
    bullet: new BulletDialog(overlayHost),
    color: new ColorDialog(overlayHost),
    enclosed: new EnclosedDialog(overlayHost),
    multilevel: new MultilevelDialog(overlayHost),
    numbering: new NumberingDialog(overlayHost),
    sort: new SortDialog(overlayHost),
  };
}

function firstLineKind(indent: RibbonState["indent"]): "none" | "first2" | "hang2" {
  return indent === "first2" || indent === "hang2" ? indent : "none";
}

function noteList(items: { id: string; text: string }[]): string {
  if (!items.length) {
    return `<span class="ho-word-review-empty">${t("暂无脚注")}</span>`;
  }
  return items
    .map((item, index) => `<button type="button" data-note-id="${escapeHtml(item.id)}">${index + 1}：${escapeHtml(item.text)}</button>`)
    .join("");
}

function isIndent(value: string): value is "none" | "first2" | "hang2" | "left2" | "right2" {
  return value === "none" || value === "first2" || value === "hang2" || value === "left2" || value === "right2";
}

function isSpacing(value: string): value is LineSpacingPreset {
  return value === "1" || value === "1.15" || value === "1.5" || value === "2" || value === "exact28";
}

function isGap(value: string): value is ParagraphGapPreset {
  return value === "0" || value === "before6" || value === "after6" || value === "after8" || value === "both6";
}

function isAsianKind(value: string): value is AsianLayoutKind {
  return value === "tatechuyoko" || value === "combine" || value === "twoInOne" || value === "fitWidth";
}

function isCaseMode(value: string): value is CaseMode {
  return (
    value === "sentence" ||
    value === "lower" ||
    value === "upper" ||
    value === "title" ||
    value === "toggle" ||
    value === "halfwidth" ||
    value === "fullwidth"
  );
}

function isPictureWrap(value: string): value is PictureWrap {
  return value === "inline" || value === "square" || value === "tight" || value === "through" || value === "topBottom" || value === "behind" || value === "front";
}

function isPicturePlace(value: string): value is PicturePlace {
  return value === "top-left" || value === "top-center" || value === "top-right" || value === "middle-left" || value === "middle-center" || value === "middle-right" || value === "bottom-left" || value === "bottom-center" || value === "bottom-right";
}

function isLayerOrderAction(value: string): value is LayerOrderAction {
  return (
    value === "bringForward" ||
    value === "bringToFront" ||
    value === "inFrontOfText" ||
    value === "sendBackward" ||
    value === "sendToBack" ||
    value === "behindText"
  );
}

function isAlignAction(value: string): value is AlignAction {
  return (
    value === "left" ||
    value === "center" ||
    value === "right" ||
    value === "top" ||
    value === "middle" ||
    value === "bottom"
  );
}

function isRotateAction(value: string): value is RotateAction {
  return value === "rotate90" || value === "rotate-90" || value === "flipH" || value === "flipV" || value === "reset";
}

function placeLabel(place: PicturePlace): string {
  const names: Record<PicturePlace, string> = {
    "top-left": "左上",
    "top-center": "上中",
    "top-right": "右上",
    "middle-left": "左中",
    "middle-center": "正中",
    "middle-right": "右中",
    "bottom-left": "左下",
    "bottom-center": "下中",
    "bottom-right": "右下",
  };
  return t(names[place]);
}

function cmText(px: number | undefined): string {
  return pxToCm(px ?? 0).toFixed(2);
}

function cmToPxSafe(cm: number): number {
  return cmToPx(Number.isFinite(cm) ? cm : 0);
}

function bulletTileMarkup(glyph: string, active: boolean): string {
  const escaped = escapeHtml(glyph);
  return `<button type="button" class="ho-word-bullet-tile${active ? " is-on" : ""}" data-bullet-symbol="${escaped}" title="${escaped}">${escaped}</button>`;
}

function numberingCardMarkup(preset: NumberingPreset, active: boolean): string {
  const samples = numberingSamples(preset);
  const rows = samples
    .map(
      (label) =>
        `<span class="ho-word-numbering-sample-row"><span class="ho-word-numbering-sample-label">${escapeHtml(label)}</span><span class="ho-word-numbering-sample-bar"></span></span>`,
    )
    .join("");
  return `<button type="button" class="ho-word-numbering-card-btn${active ? " is-on" : ""}" data-num-fmt="${escapeHtml(preset.numFmt)}" data-num-text="${escapeHtml(preset.lvlText)}" data-num-start="${preset.start}" title="${escapeHtml(samples.join(" "))}">${rows}</button>`;
}

function multilevelPresetCardMarkup(preset: MultilevelPreset, active: boolean): string {
  const rows = multilevelSamples(preset.levels, !!preset.linkHeading);
  const body = multilevelRowsInnerMarkup(rows);
  const title = rows.map((row) => `${row.label}${row.heading ? ` ${localizedListHeading(row.heading)}` : ""}`).join(" / ");
  return `<button type="button" class="ho-word-numbering-card-btn ho-word-multilevel-card-btn${active ? " is-on" : ""}" data-ml-preset="${escapeHtml(preset.id)}" title="${escapeHtml(title)}">${body}</button>`;
}

function multilevelRowsCardMarkup(rows: MultilevelPreviewRow[], active: boolean): string {
  const body = multilevelRowsInnerMarkup(rows);
  return `<div class="ho-word-numbering-card-btn ho-word-multilevel-card-btn ho-word-ml-current-card${active ? " is-on" : ""}">${body}</div>`;
}

function multilevelRowsInnerMarkup(rows: MultilevelPreviewRow[]): string {
  return rows
    .map((row) => {
      const indent = row.ilvl * 7;
      const heading = row.heading ? `<span class="ho-word-ml-sample-heading">${escapeHtml(localizedListHeading(row.heading))}</span>` : "";
      const label = row.label
        ? `<span class="ho-word-ml-sample-label">${escapeHtml(row.label)}</span>`
        : "";
      return `<span class="ho-word-numbering-sample-row" style="padding-left:${indent}px">${label}${heading}<span class="ho-word-numbering-sample-bar"></span></span>`;
    })
    .join("");
}

function escapeHtml(value: string): string {
  return value.replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[ch] ?? ch);
}

function pictureFormatPressed(action: PictureAppearanceAction, format: PictureAppearance): boolean {
  switch (action.type) {
    case "style": {
      const style: Partial<PictureAppearance> = PICTURE_STYLES[action.style].format;
      return samePictureBorder(style.border, format.border) && !!style.rounded === !!format.rounded && !!style.shadow === !!format.shadow;
    }
    case "border": return samePictureBorder(action.border, format.border);
    case "correction": return action.brightness === (format.brightness ?? 0) && action.contrast === (format.contrast ?? 0);
    case "color": return action.color === format.color;
    case "opacity": return Math.abs(action.opacity - (format.opacity ?? 1)) < 0.001;
    case "shadow": return action.enabled === !!format.shadow;
    default: return false;
  }
}

function samePictureBorder(a?: PictureAppearance["border"], b?: PictureAppearance["border"]): boolean {
  if (!a || !b) return a === b;
  return a.color.toLowerCase() === b.color.toLowerCase() && Math.abs(a.width - b.width) < 0.05;
}
