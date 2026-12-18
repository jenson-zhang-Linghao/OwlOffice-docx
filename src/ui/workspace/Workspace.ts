import { columnGeometry } from "../../layout/page/Columns";
import { columnSpace, PageLayoutCommand, dimensions, type PagePatch } from "../../edit/PageLayoutCommand";
import { DEFAULT_LOCALE, supportedLocale, t, type Locale } from "../locale";
import { BandEditors } from "../../editor/BandEditors";
import { BodyEditor } from "../../editor/BodyEditor";
import { FooterEditor } from "../../editor/FooterEditor";
import { HeaderEditor } from "../../editor/HeaderEditor";
import { EditorEvents } from "../../editor/types/EditorEvents";
import { BAND_DEFAULT_DISTANCE, bandInheritance, hasBandSource, HeaderFooterCommand, type BandSlot, type BandTarget } from "../../edit/HeaderFooterCommand";
import { HeaderFooterResolver } from "../../layout/page/HeaderFooterResolver";
import { Block } from "../../model/block/Block";
import { Paragraph } from "../../model/block/Paragraph";
import { Document } from "../../model/document/Document";
import type { CoverTemplateId } from "../../model/document/CoverPage";
import type { HeaderFooterType } from "../../model/document/DocumentKind";
import { normalSize } from "../../layout/line/FontGrid";
import { assignSections, fieldValues, formatPageNumber, labelPages, type PageLabel, type PageNumberField } from "../../model/document/PageLabel";
import { Section } from "../../model/document/Section";
import { WordStreamBuilder } from "../../model/flatten/WordStreamBuilder";
import type { Drawing } from "../../model/inline/Drawing";
import type { Table, TableCell } from "../../model/table/Table";
import { tableFormula, TABLE_DIRECTIONS, TABLE_FUNCTIONS } from "../../model/table/TableFormula";
import { DEFAULT_FONT_SIZE } from "../../layout/LayoutConstants";
import { pxToPt } from "../../shared/units";
import { fieldArgs, linkLabel, parseLinkInput } from "../../model/field/TextLink";
import { mergeRunStyle, resolveFontFamily, type RunStyle } from "../../model/style/RunStyle";
import { WORD_DEFAULT_PARAGRAPH, WORD_DEFAULT_RUN } from "../../model/style/StyleSheet";
import { Clipboard, imageFileFromData, payloadFromData } from "../../edit/Clipboard";
import { ClipboardPayload } from "../../edit/ClipboardPayload";
import { CommentCommand } from "../../edit/CommentCommand";
import { FootnoteCommand } from "../../edit/FootnoteCommand";
import { HyperlinkCommand } from "../../edit/HyperlinkCommand";
import { RevisionCommand } from "../../edit/RevisionCommand";
import { DeleteCommentCommand } from "../../edit/DeleteCommentCommand";
import { adjacentComment, adjacentRevision, selectedRevisions, type ReviewDirection } from "../../edit/ReviewNavigation";
import { nextReviewId, sameRevision, type NoteKind, type RevisionMark } from "../../model/review/Review";
import { bibliographyText, citationTag, citationText, type CitationDetails, type CitationStyle } from "../../model/reference/Citation";
import { CAPTION_LABELS, captionKind, referenceTargets, type CaptionKind, type CrossReferenceKind } from "../../model/reference/References";
import { collectStories, findInStories, indexAtOrAfter, indexBefore, type FindHit, type FindQuery, type FindStatus } from "../../edit/Find";
import { DeleteCommand, type DeleteDirection } from "../../edit/DeleteCommand";
import { FormatCommand, gapPreset, indentPreset, spacingPreset, type FormatAction } from "../../edit/FormatCommand";
import { activeCharacterStyle, activeParagraphStyle } from "../../model/style/StyleGallery";
import { AsianLayoutCommand, inspectAsianLayout, type AsianLayoutAction, type AsianLayoutStateInfo } from "../../edit/AsianLayoutCommand";
import { EnclosedCommand, inspectEnclosed, type EnclosedAction, type EnclosedStateInfo } from "../../edit/EnclosedCommand";
import { ParagraphBorderCommand, inspectParagraphBorders } from "../../edit/ParagraphBorderCommand";
import { ShadingCommand, paragraphShadingHex } from "../../edit/ShadingCommand";
import { SortCommand, inspectSortTarget, type SortOptions, type SortTargetInfo } from "../../edit/SortCommand";
import { ChangeCaseCommand, type CaseMode } from "../../edit/ChangeCaseCommand";
import type { AsianLayoutKind } from "../../model/inline/AsianLayout";
import {
  captureFormatSample,
  FormatPainterCommand,
  type FormatPainterMode,
  type FormatSample,
} from "../../edit/FormatPainter";
import { InsertObjectCommand } from "../../edit/InsertObjectCommand";
import { CoverPageCommand } from "../../edit/CoverPageCommand";
import { InsertTextBoxCommand } from "../../edit/InsertTextBoxCommand";
import { TextBoxFormatCommand, textBoxFormat } from "../../edit/TextBoxFormatCommand";
import type { TextBoxDirection, TextBoxFormat } from "../../model/graphic/Shape";
import { Rect } from "../../shared/geometry/Rect";
import { TextBoxDrawController } from "./TextBoxDrawController";
import { TableDrawController } from "./TableDrawController";
import { cellVisibleRect } from "../../render/table/TableGeometry";
import { drawingFromFile } from "../../edit/PictureFile";
import { canEditPicturePixels, editPicturePixels } from "../../edit/PicturePixels";
import { applyPictureAppearance, centeredPictureCrop, isPictureCrop, type PictureAppearanceAction } from "../../model/graphic/PictureAppearance";
import {
  applyDrawingAlign,
  applyLayerOrder,
  applyRotateAction,
  collectAnchoredEntries,
  distributeAnchoredDrawings,
  DrawingBatchCommand,
  type AlignAction,
  type AlignReference,
  type DistributeAction,
  type DrawingBatchEntry,
  type LayerOrderAction,
  type RotateAction,
} from "../../edit/ArrangeCommand";
import {
  applyPicturePlace,
  applyPictureSize,
  applyPictureWrap,
  canDragPicture,
  findDrawingNode,
  minimumTextBoxSize,
  PictureTransformCommand,
  PICTURE_WRAP_GAP,
  pictureWrapOffset,
  RemoveAnchoredDrawingCommand,
  resizedPicture,
  restorePicture,
  samePicture,
  snapPicture,
  syncPictureStream,
  picturePlaceOf,
  pictureWrapOf,
  type PicturePlace,
  type PictureSnap,
  type PictureWrap,
} from "../../edit/PictureTransform";
import { OutlineCommand, type OutlineAction } from "../../edit/OutlineCommand";
import {
  activeMultilevelPresetId,
  bulletGlyphOf,
  currentListPreview,
  documentBullets,
  documentNumberings,
  numberingPresetOf,
} from "../../edit/OutlineNumbering";
import { InsertCommand } from "../../edit/InsertCommand";
import { ReplaceCommand } from "../../edit/ReplaceCommand";
import { TableBorderCommand } from "../../edit/TableBorderCommand";
import {
  applyColumnWidths,
  applyRowHeight,
  restoreTableMetrics,
  snapTableMetrics,
  TableMetricCommand,
} from "../../edit/TableResize";
import { TableStructureCommand } from "../../edit/TableStructureCommand";
import { SplitTableCommand } from "../../edit/SplitTableCommand";
import {
  applyTableDimensions, canMergeCells, inspectTableLayout, tableAxes, tablePlainText,
  type TableLayoutAction, type TableTarget,
} from "../../edit/TableLayout";
import { TocCommand } from "../../edit/TocCommand";
import { CitationCommand, InsertReferenceField, InsertReferenceParagraphs, OutlineLevelCommand, referenceBlock, type BookmarkAddition } from "../../edit/ReferenceCommands";
import { isTocStart, outlineLevelOf } from "../../model/toc/Toc";
import { TableBorderApplier, type TableBorderMode, type TableBorderPen } from "../../edit/TableBorderApplier";
import { DocxWriter } from "../../io/docx/writer/DocxWriter";
import type { RibbonState } from "../ribbon/Ribbon";
import { Draw } from "../../render/canvas/Draw";
import { Viewport } from "../../render/canvas/Viewport";
import { SelectionPane, selectionPaneLabel, type SelectionPaneItem } from "./SelectionPane";
import { NavigationPane, type NavigationTab, type PagePreview } from "./NavigationPane";
import { WorkspaceRuler } from "./WorkspaceRuler";
import { indentMarkers, type IndentMarker } from "../../edit/RulerIndent";
import { buildFieldView } from "../../model/field/FieldDisplay";
import { CommentMargin } from "./CommentMargin";
import { PagePainter } from "../../render/page/PagePainter";
import { PageSetup } from "../../render/page/PageSetup";
import { drawingRotationRadians } from "../../model/graphic/DrawingTransform";
import { imageCache } from "../../render/image/ImageCache";
import { CaretView } from "../../selection/CaretView";
import { FindPainter } from "../../selection/FindPainter";
import { HitTester, type CaretBox, type HitContext, type PictureBox } from "../../selection/HitTester";
import { PointerController } from "../../selection/PointerController";
import { PictureTransformController } from "../../selection/PictureTransformController";
import { TableResizeController } from "../../selection/TableResizeController";
import { Selection } from "../../selection/Selection";
import { SelectionPainter } from "../../selection/SelectionPainter";
import { SelectionFragment } from "../../selection/SelectionFragment";
import { SelectionText } from "../../selection/SelectionText";
import { CaretPos } from "../../selection/CaretPos";
import { caretRank, cellsInReadingOrder, coverFlow } from "../../selection/MainWalk";
import { SelRange } from "../../selection/SelRange";
import { storyKind, storySection, type StoryRef } from "../../selection/StoryRef";
import { ContextMenuController } from "../contextmenu/ContextMenuController";
import type { TextMenuState } from "../contextmenu/ContextMenuItem";
import { EditImpact } from "../../edit/EditImpact";
import { History } from "../../edit/History";
import { InputController } from "../../edit/InputController";
import { Mutator } from "../../edit/Mutator";
import { Relayout } from "../../edit/Relayout";
import type { PageRange, StoryEditor } from "../../editor/StoryEditor";
import { printImages } from "./PrintPages";
import { MAX_ZOOM, MIN_ZOOM, stepZoom } from "./ZoomLevels";
import { SIDE_PAD, TOP_PAD, pageOriginX, pageOrigins, visiblePageRange } from "./WorkspaceLayout";

const WORKSPACE_BG = "#c5c5c5";
type StatusChange = "view" | "content";

export class Workspace {
  readonly draw: Draw;
  readonly viewport: Viewport;
  readonly pageSetup: PageSetup;
  readonly selection = new Selection();
  private readOnly = false;
  readonly history = new History(() => !this.readOnly, () => this.notifyUi());
  readonly mutator = new Mutator();
  readonly clipboard = new Clipboard();
  pageCount = 1;
  private zoomMode: "auto" | "manual" | "width" | "page" = "auto";

  private readonly hostEl: HTMLElement;
  private readonly selectionPane: SelectionPane;
  private readonly navigationPane: NavigationPane;
  private readonly stageFrame: HTMLElement;
  private readonly ruler: WorkspaceRuler;
  private documentLocale: Locale = DEFAULT_LOCALE;
  private readonly textBoxHint: HTMLElement;
  private readonly tableDrawHint: HTMLElement;
  private readonly exitFocus: HTMLButtonElement;
  private focusMode = false;
  private showRuler = false;
  private showPageGrid = false;
  private navigationSearch = false;
  private navigationScroll?: { page: number; top: number };
  private lastNavigationY?: number;
  private readonly commentMargin: CommentMargin;
  private commentDraft?: Pick<Selection, "ranges" | "primary" | "flow">;
  private reviewHasRevisions?: boolean;
  private nextRevisionNumber?: number;
  private typingRevision?: RevisionMark;
  private readonly root: HTMLElement;
  private readonly sizer: HTMLElement;
  private readonly overlay: Draw;
  private scrollFrame: number | null = null;
  private readonly painter = new PagePainter();
  private readonly findPainter = new FindPainter();
  private readonly hit = new HitTester();
  private findHits: FindHit[] = [];
  private findIndex = -1;
  private findQueryKey = "";
  private readonly selectionPainter: SelectionPainter;
  private readonly pointer: PointerController;
  private readonly pictureTransform: PictureTransformController;
  private readonly textBoxDraw: TextBoxDrawController;
  private readonly tableDraw: TableDrawController;
  private readonly tableResize: TableResizeController;
  private pictureFocus: PictureBox | null = null;
  private holdingPicture = false;
  private pictureMovePreview: PictureBox | null = null;
  private pictureMoveFrame: number | null = null;
  private readonly contextMenu: ContextMenuController;
  private readonly caret: CaretView;
  private readonly selectionText = new SelectionText();
  private readonly selectionFragment = new SelectionFragment();
  readonly relayout: Relayout;
  private readonly input: InputController;
  private readonly uiListeners: Array<(revealTableLayout?: boolean) => void> = [];
  private readonly statusListeners = new Set<(change: StatusChange) => void>();
  onPictureReadError?: (error: unknown) => void;
  private findRequest?: (replace: boolean) => void;
  private readonly saveListeners: Array<() => void> = [];
  private readonly writer = new DocxWriter();
  private readonly borderApplier = new TableBorderApplier();
  private borderPen: TableBorderPen = { type: "single", size: "12", color: "#000000" };
  private showMarks = false;
  private formatPainterMode: FormatPainterMode = "off";
  private formatSample: FormatSample | null = null;
  private body?: BodyEditor;
  private headerBands: BandEditors[] = [];
  private footerBands: BandEditors[] = [];
  private pageLabels: PageLabel[] = [];
  private bandEdit?: { slot: BandSlot; sectionIndex: number; pageInSection: number };
  private bandReturn?: CaretPos;
  private bandBodyVisible = true;
  private readonly stopImages: () => void;

  constructor(host: HTMLElement, pageSetup = PageSetup.a4()) {
    this.pageSetup = pageSetup;
    this.viewport = new Viewport();
    this.selectionPainter = new SelectionPainter(this.hit);

    this.hostEl = host;
    host.classList.add("ho-word-workspace");
    host.replaceChildren();

    this.stageFrame = document.createElement("div");
    this.stageFrame.className = "ho-word-stage";
    const stage = document.createElement("div");
    stage.className = "ho-word-page-area";
    this.ruler = new WorkspaceRuler(stage, (marker, position) => this.applyRulerIndent(marker, position));
    this.stageFrame.append(stage, this.ruler.el);

    const scroll = document.createElement("div");
    scroll.className = "ho-word-scroll";
    this.root = scroll;

    this.sizer = document.createElement("div");
    this.sizer.className = "ho-word-sizer";
    scroll.appendChild(this.sizer);
    this.commentMargin = new CommentMargin(this.hit, () => this.stories(), (id) => this.showComment(id));
    scroll.appendChild(this.commentMargin.el);

    const canvas = document.createElement("canvas");
    canvas.className = "ho-word-canvas";
    const overlay = document.createElement("canvas");
    overlay.className = "ho-word-canvas";
    overlay.setAttribute("aria-hidden", "true");

    stage.appendChild(scroll);
    stage.appendChild(canvas);
    stage.appendChild(overlay);
    const textBoxHint = this.textBoxHint = document.createElement("div");
    textBoxHint.className = "ho-word-textbox-hint";
    textBoxHint.setAttribute("role", "status");
    textBoxHint.hidden = true;
    textBoxHint.textContent = t("拖动绘制文本框，单击或按 Enter 放置，Esc 取消");
    stage.appendChild(textBoxHint);
    const tableDrawHint = this.tableDrawHint = textBoxHint.cloneNode(false) as HTMLElement;
    stage.appendChild(tableDrawHint);
    this.exitFocus = document.createElement("button");
    this.exitFocus.type = "button";
    this.exitFocus.className = "ho-word-focus-exit";
    this.exitFocus.textContent = t("退出专注");
    this.exitFocus.title = t("退出专注 (Esc)");
    this.exitFocus.hidden = true;
    this.exitFocus.addEventListener("click", () => this.setFocusMode(false));
    stage.append(this.exitFocus);
    this.caret = new CaretView(stage);

    this.navigationPane = new NavigationPane({
      document: () => this.bodyDocument(),
      pageCount: () => this.pageCount,
      search: (text) => this.searchFromNavigation(text),
      resultLocation: (hit) => this.navigationResultLocation(hit),
      clearSearch: () => this.clearNavigationSearch(),
      selectResult: (index) => this.showHit(index),
      jumpHeading: (paragraph) => this.jumpFromNavigation(paragraph),
      jumpPage: (page) => this.jumpToPage(page),
      preview: (pages) => this.paintPagePreviews(pages),
      resize: () => this.resizeViewport(),
      close: () => this.setNavigationOpen(false),
    });
    this.selectionPane = new SelectionPane({
      items: () => this.selectionPaneItems(),
      select: (box) => this.selectFromPane(box),
      toggleVisibility: (box) => this.toggleDrawingVisibility(box),
      setAllVisibility: (hidden) => this.setAllDrawingsVisibility(hidden),
      moveOrder: (box, direction) => this.moveDrawingOrderFromPane(box, direction),
      close: () => this.setSelectionPaneOpen(false),
    });

    host.appendChild(this.navigationPane.el);
    host.appendChild(this.stageFrame);
    host.appendChild(this.selectionPane.el);

    this.draw = new Draw(canvas);
    this.overlay = new Draw(overlay);
    this.stopImages = imageCache.onReady(() => {
      this.navigationPane.invalidatePreviews();
      this.paint();
    });
    this.root.addEventListener("scroll", this.onScroll, { passive: true });
    this.root.addEventListener("wheel", this.onWheel, { passive: false });
    window.visualViewport?.addEventListener("resize", this.onVisualViewport);
    window.visualViewport?.addEventListener("scroll", this.onVisualViewport);
    this.relayout = new Relayout(this);
    this.input = new InputController(this);
    this.input.attach(stage);
    this.textBoxDraw = new TextBoxDrawController(this.root, {
      toWorld: (x, y) => this.clientToWorld(x, y),
      pageAt: (point) => this.textBoxPageAt(point.x, point.y),
      caret: () => this.caretWorld(),
      onChange: () => {
        textBoxHint.hidden = !this.textBoxDraw.direction;
        this.paintSelection();
        for (const handler of this.uiListeners) {
          handler();
        }
      },
      place: (direction, bounds) => this.placeTextBox(direction, bounds),
    });
    this.tableDraw = new TableDrawController(this.root, {
      toWorld: (x, y) => this.clientToWorld(x, y),
      zoom: () => this.viewport.zoom || 1,
      boxAt: (point) => {
        const ctx = this.hitContext();
        const pos = this.hit.hit(point.x, point.y, ctx);
        if (pos?.story.slot !== "cell") return undefined;
        return this.hit.cellBoxes(pos.story.cell, ctx).find((box) => {
          const rect = cellVisibleRect(box);
          return point.x >= rect.x && point.x <= rect.x + rect.width && point.y >= rect.y && point.y <= rect.y + rect.height;
        });
      },
      redraw: () => this.paintSelection(),
      modeChanged: () => {
        tableDrawHint.hidden = !this.tableDraw.mode;
        this.syncTableDrawHint();
        this.paintSelection();
        for (const handler of this.uiListeners) handler();
      },
      split: (cell, draft) => {
        const host = this.relayout.findCellHost(cell);
        if (!host) return;
        const horizontal = draft.rows === 2;
        const sizes = horizontal ? host.table.rowHeights : host.table.columnWidths;
        const start = horizontal ? cell.rowIndex : cell.colIndex;
        const span = horizontal ? cell.rowSpan : cell.colSpan;
        let offset = draft.position;
        for (let i = start; i < start + span; i += 1) {
          const size = sizes[i];
          if (offset <= size + 0.01) {
            const fraction = (i - start + Math.min(1, offset / size)) / span;
            this.selection.collapse(new CaretPos({ slot: "cell", cell }, cell.document.words.head, false));
            this.history.do(new TableStructureCommand(this, host.table, host.parent, cell, {
              type: "splitInto", cell, rows: draft.rows, columns: draft.columns, fraction,
            }));
            return;
          }
          offset -= size;
        }
      },
      erase: (first, second) => {
        const host = this.relayout.findCellHost(first);
        const cells = [first, second];
        if (!host || !tableHasDirectCell(host.table, second) || !canMergeCells(cells)) return;
        this.selection.collapse(new CaretPos({ slot: "cell", cell: first }, first.document.words.head, false));
        this.history.do(new TableStructureCommand(this, host.table, host.parent, first, { type: "merge", cells }));
      },
    });
    this.pointer = new PointerController({
      selection: this.selection,
      hitClient: (x, y) => this.hitClient(x, y),
      cellsInRect: (from, to) => this.cellsInRect(from, to),
      sameFlow: (from, to) => this.sameFlow(from, to),
      followLink: (pos) => this.followLink(pos),
      onChange: (selectedWholeTable) => {
        this.navigationScroll = undefined;
        this.input.resetColumn();
        this.input.clearPending();
        if (document.activeElement?.closest(".ho-word-navigation, .ho-word-rulers")) this.input.focus();
        this.onSelectionChange(false, selectedWholeTable);
      },
      onPointerUp: () => {
        if (this.formatPainterMode !== "off") {
          this.applyFormatPainter();
        }
      },
    });
    this.pointer.attach(this.root);
    document.addEventListener("keydown", this.onGlobalKeyDown);
    this.pictureTransform = new PictureTransformController({
      clientToWorld: (x, y) => this.clientToWorld(x, y),
      zoom: () => this.viewport.zoom || 1,
      selectedPicture: () => this.selectedPicture(),
      pictureAt: (x, y) => this.pictureAtWorld(x, y),
      selectPicture: (box) => this.selectPicture(box),
      previewResize: (box, start, handle, dx, dy, lock) => this.previewPictureResize(box, start, handle, dx, dy, lock),
      previewRotate: (box, start, angle) => this.previewPictureRotate(box, start, angle),
      previewMove: (box, start, dx, dy) => this.previewPictureMove(box, start, dx, dy),
      commit: (box, before) => this.commitPicture(box, before),
      revert: (box, before) => this.revertPicture(box, before),
    });
    this.pictureTransform.attach(this.root);
    this.tableResize = new TableResizeController({
      clientToWorld: (x, y) => this.clientToWorld(x, y),
      zoom: () => this.viewport.zoom || 1,
      guideAt: (x, y, slop) => {
        const ctx = this.hitContext();
        return this.bandEdit || this.hit.tableHandleAt(x, y, ctx) ? null : this.hit.tableGuide(x, y, ctx, slop);
      },
      previewColumns: (guide, widths, indent, adjustIndent) => {
        applyColumnWidths(guide.table, widths, adjustIndent ? indent : undefined);
        this.reflowTable(guide.story, guide.paragraph);
      },
      previewRow: (guide, height) => {
        applyRowHeight(guide.table, guide.index, height);
        this.reflowTable(guide.story, guide.paragraph);
      },
      commit: (guide, before) => {
        const after = snapTableMetrics(guide.table);
        this.history.do(new TableMetricCommand(this, guide.table, guide.story, guide.paragraph, before, after));
      },
      revert: (guide, before) => {
        restoreTableMetrics(guide.table, before);
        this.reflowTable(guide.story, guide.paragraph);
      },
    });
    this.tableResize.attach(this.root);
    this.root.addEventListener("dblclick", this.onDoubleClick);
    this.contextMenu = new ContextMenuController({
      isReadOnly: () => this.readOnly,
      selection: this.selection,
      hitClient: (x, y) => this.hitClient(x, y),
      flowOwner: (pos) => this.flowOwner(pos),
      pictureAtClient: (x, y) => this.pictureAtClient(x, y),
      selectPicture: (box) => this.selectPicture(box),
      onSelectionChange: () => {
        this.input.resetColumn();
        this.input.clearPending();
        this.onSelectionChange();
      },
      copy: () => this.copy(),
      cut: () => this.cut(),
      paste: () => this.paste(),
      deleteSelection: () => this.deleteContent("backward"),
      tableMenuState: () => this.tableMenuState(),
      pictureWrap: () => this.currentPictureWrap(),
      insertTableRow: (where) => this.insertTableRow(where),
      insertTableColumn: (where) => this.insertTableColumn(where),
      deleteTableRow: () => this.deleteTableRow(),
      deleteTableColumn: () => this.deleteTableColumn(),
      deleteTable: () => this.deleteTable(),
      mergeTableCells: () => this.mergeTableCells(),
      splitTableCell: () => this.splitTableCell(),
      applyPictureWrap: (wrap) => this.applyPictureWrap(wrap),
      textMenuState: () => this.textMenuState(),
      applyFormat: (action) => this.applyFormat(action),
      applyOutline: (action) => this.applyOutline(action),
      applyLink: (raw) => this.applyLink(raw),
      clearLink: () => this.clearLink(),
      beginComment: () => this.beginComment(),
      openFind: (replace) => this.requestFind(replace),
    });
    this.contextMenu.attach(host, this.root);
    this.layout();
  }

  setPageCount(count: number): void {
    this.pageCount = Math.max(1, count);
    this.layout();
  }

  refreshLocale(): void {
    this.navigationPane.refreshLocale();
    this.selectionPane.refreshLocale();
    this.commentMargin.refreshLocale();
    this.ruler.refreshLocale();
    this.contextMenu.menu.hide();
    this.textBoxHint.textContent = t("拖动绘制文本框，单击或按 Enter 放置，Esc 取消");
    this.exitFocus.textContent = t("退出专注");
    this.exitFocus.title = t("退出专注 (Esc)");
    this.syncTableDrawHint();
    this.resizeViewport();
  }

  private syncTableDrawHint(): void {
    this.tableDrawHint.textContent = this.tableDraw.mode === "draw-table"
      ? t("在单元格内拖动绘制分隔线，Esc 退出")
      : t("单击相邻单元格之间的分隔线进行合并，Esc 退出");
  }

  load(document: Document, fallbackLocale: Locale = DEFAULT_LOCALE, focus = true): void {
    this.documentLocale = supportedLocale(document.props.language) ?? fallbackLocale;
    this.pictureTransform.cancel();
    this.textBoxDraw.cancel();
    this.tableDraw.cancel();
    this.bandEdit = undefined;
    this.bandReturn = undefined;
    this.body?.dispose();
    this.disposeBands();
    this.selection.clear();
    this.commentDraft = undefined;
    this.reviewHasRevisions = undefined;
    this.nextRevisionNumber = undefined;
    this.typingRevision = undefined;
    this.pictureFocus = null;
    this.formatPainterMode = "off";
    this.formatSample = null;
    this.syncFormatPainterClass();
    this.history.clear();
    this.invalidateFind();
    this.navigationSearch = false;
    this.navigationScroll = undefined;
    this.lastNavigationY = undefined;
    this.applyPageSetup(document);

    const shared = { draw: this.draw, viewport: this.viewport, pageSetup: this.pageSetup };
    this.body = new BodyEditor(shared);
    this.mountBands(document);
    this.syncBandExtents(document);
    this.body.attach().load(document).flush();
    this.commentMargin.reset(document);
    this.syncShowMarks();

    this.refreshPageLabels(this.body.pageCount());
    this.setPageCount(this.body.pageCount());
    this.input.clearPending();
    this.placeCaret();
    this.onSelectionChange(false, false, focus);
    this.navigationPane.reset();
    this.syncNavigation(true);
    this.notifyStatus("content");
  }

  bodyDocument(): Document | null {
    return this.body?.document ?? null;
  }

  reloadBands(): void {
    const document = this.body?.document;
    if (!document) {
      return;
    }
    this.disposeBands();
    this.mountBands(document);
    this.commentMargin.invalidate();
    if (this.syncBandExtents() || document.evenAndOddHeaders || document.sections[0]?.titlePg) {
      this.relayout.layoutStory({ slot: "body" });
    } else {
      this.refreshPageLabels();
    }
  }

  newBlank(locale: Locale = DEFAULT_LOCALE, focus = true): void {
    const document = new Document();
    document.props.language = locale;
    document.styles.docDefaults = { ...WORD_DEFAULT_PARAGRAPH };
    document.styles.docDefaultRun = { ...WORD_DEFAULT_RUN };
    const paragraph = new Paragraph(1);
    paragraph.attrs = { ...document.styles.docDefaults };
    paragraph.inheritedRunStyle = { ...document.styles.docDefaultRun };
    const block = new Block();
    block.style = { ...paragraph.inheritedRunStyle };
    paragraph.addBlock(block);
    document.addParagraph(paragraph);
    new WordStreamBuilder().buildStoryOnly(document);
    this.load(document, locale, focus);
  }

  applyFormat(action: FormatAction): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new FormatCommand(this, action, this.body.document.styles));
  }

  applyCase(mode: CaseMode): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new ChangeCaseCommand(this, mode));
  }

  inspectEnclosed(): EnclosedStateInfo {
    if (this.body?.document && this.selection.isEmpty()) {
      this.placeCaret();
    }
    return inspectEnclosed(this);
  }

  applyEnclosed(action: EnclosedAction): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new EnclosedCommand(this, action));
  }

  inspectAsianLayout(kind: AsianLayoutKind = "twoInOne"): AsianLayoutStateInfo {
    if (this.body?.document && this.selection.isEmpty()) {
      this.placeCaret();
    }
    return inspectAsianLayout(this, kind);
  }

  applyAsianLayout(action: AsianLayoutAction): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new AsianLayoutCommand(this, action));
  }

  inspectSort(): SortTargetInfo {
    if (this.body?.document && this.selection.isEmpty()) {
      this.placeCaret();
    }
    const tableTarget = this.selectedTable();
    if (tableTarget) {
      return inspectSortTarget(this, {
        table: tableTarget.table,
        colIndex: tableTarget.cells[0]?.colIndex ?? 0,
      });
    }
    return inspectSortTarget(this);
  }

  applySort(options: SortOptions): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    const tableTarget = this.selectedTable();
    if (tableTarget && tableTarget.cells[0]) {
      const host = this.relayout.findCellHost(tableTarget.cells[0]);
      if (host) {
        if (tableTarget.table.rows.some((row) => row.cells.some((cell) => cell.rowSpan > 1))) return;
        this.history.do(
          new SortCommand(this, options, {
            table: tableTarget.table,
            story: tableTarget.story,
            paragraph: host.paragraph,
            colIndex: tableTarget.cells[0].colIndex,
          }),
        );
        return;
      }
    }
    this.history.do(new SortCommand(this, options));
  }

  toggleShowMarks(): void {
    this.showMarks = !this.showMarks;
    this.syncShowMarks();
    this.paint();
    this.onSelectionChange();
  }

  applyShading(color: string): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    const tableTarget = this.selectedTable();
    if (tableTarget) {
      this.history.do(
        new ShadingCommand(this, { kind: "cells", cells: tableTarget.cells, story: tableTarget.story }, color),
      );
      return;
    }
    const paraTarget = this.selectedParagraphTarget();
    if (paraTarget) {
      this.history.do(
        new ShadingCommand(this, { kind: "paragraphs", paragraphs: paraTarget.paragraphs, story: paraTarget.story }, color),
      );
    }
  }

  applyOutline(action: OutlineAction): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new OutlineCommand(this, action));
  }

  formatPainterState(): FormatPainterMode {
    return this.formatPainterMode;
  }

  startFormatPainter(locked = false): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    if (this.formatPainterMode === "off" || !this.formatSample) {
      const sample = captureFormatSample(this);
      if (!sample) {
        return;
      }
      this.formatSample = sample;
    }
    this.formatPainterMode = locked ? "locked" : "once";
    this.syncFormatPainterClass();
    this.notifyUi();
  }

  cancelFormatPainter(): boolean {
    if (this.formatPainterMode === "off") {
      return false;
    }
    this.formatPainterMode = "off";
    this.syncFormatPainterClass();
    this.notifyUi();
    return true;
  }

  copyFormat(): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    const sample = captureFormatSample(this);
    if (sample) {
      this.formatSample = sample;
    }
  }

  pasteFormat(): void {
    if (!this.body?.document || !this.formatSample) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new FormatPainterCommand(this, this.formatSample));
  }

  applyFormatPainter(): void {
    if (!this.body?.document || !this.formatSample) {
      if (this.formatPainterMode === "once") {
        this.cancelFormatPainter();
      }
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new FormatPainterCommand(this, this.formatSample));
    if (this.formatPainterMode === "once") {
      this.cancelFormatPainter();
    }
  }

  private syncFormatPainterClass(): void {
    this.hostEl.classList.toggle("is-format-painter", this.formatPainterMode !== "off");
  }

  private notifyUi(): void {
    this.selectionPane.sync();
    for (const handler of this.uiListeners) {
      handler();
    }
  }

  private onGlobalKeyDown = (event: KeyboardEvent): void => {
    const embedded = this.hostEl.closest(".ho-word-app.is-embedded");
    if (embedded && (!(event.target instanceof Node) || !embedded.contains(event.target))) return;
    if (event.key === "Escape" && this.ruler.cancelDrag()) {
      event.preventDefault();
      return;
    }
    if (event.key === "Escape" && this.bandEdit && !event.defaultPrevented && !document.querySelector("dialog[open], .ho-word-drop.is-open")) {
      event.preventDefault();
      this.closeBand();
      return;
    }
    if (event.key === "Escape" && this.focusMode && !event.defaultPrevented && !document.querySelector("dialog[open]")) {
      event.preventDefault();
      this.setFocusMode(false);
      return;
    }
    if (event.key === "Escape" && this.formatPainterMode !== "off") {
      event.preventDefault();
      this.cancelFormatPainter();
    }
  };

  async copy(): Promise<void> {
    const picture = this.selectedPicture();
    if (picture) {
      if (!picture.drawing.shape?.text) {
        await this.clipboard.write(ClipboardPayload.picture(picture.drawing));
      }
      return;
    }
    if (!this.selectionText.hasCopyableContent(this.selection)) {
      return;
    }
    const origin = this.selection.flow?.anchor ?? this.selection.caret();
    await this.clipboard.write(
      this.selectionFragment.extract(this.selection, this.selectedTable()?.table, origin ? this.flowOwner(origin) : null),
    );
  }

  async cut(): Promise<void> {
    if (this.readOnly) return;
    const picture = this.selectedPicture();
    if (picture) {
      if (!picture.drawing.shape?.text) {
        await this.copy();
        this.deleteContent("backward");
      }
      return;
    }
    if (!this.selectionText.hasCopyableContent(this.selection)) {
      return;
    }
    await this.copy();
    this.history.do(new DeleteCommand(this, "backward"));
  }

  async paste(data?: DataTransfer | null): Promise<void> {
    if (this.readOnly) return;
    const offered = payloadFromData(data);
    if (offered && !offered.empty) {
      this.history.do(new InsertCommand(this, offered));
      return;
    }
    const file = imageFileFromData(data ?? undefined);
    if (file) {
      await this.insertPictureFile(file);
      return;
    }
    const payload = await this.clipboard.read();
    if (payload.empty) {
      return;
    }
    this.history.do(new InsertCommand(this, payload));
  }

  deleteSelection(): void {
    this.deleteContent("backward");
  }

  deleteContent(direction: DeleteDirection): void {
    if (this.removeSelectedPicture()) {
      return;
    }
    this.history.do(new DeleteCommand(this, direction));
  }

  applyTableBorder(mode: TableBorderMode): void {
    const target = this.selectedTable();
    if (target) {
      this.history.do(new TableBorderCommand(this, target, mode, { ...this.borderPen }));
      return;
    }
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    const paraTarget = this.selectedParagraphTarget();
    if (paraTarget) {
      this.history.do(
        new ParagraphBorderCommand(this, paraTarget.story, paraTarget.paragraphs, mode, { ...this.borderPen }),
      );
    }
  }

  setBorderPen(pen: Partial<TableBorderPen>): void {
    this.borderPen = { ...this.borderPen, ...pen };
  }

  insertTableRow(where: "above" | "below" = "below"): void {
    this.runTableOp((target) => ({
      type: "insertRow",
      index:
        where === "above"
          ? Math.min(...target.cells.map((cell) => cell.rowIndex))
          : Math.max(...target.cells.map((cell) => cell.rowIndex + Math.max(1, cell.rowSpan) - 1)) + 1,
    }));
  }

  deleteTableRow(): void {
    this.runTableOp((target) => ({
      type: "deleteRow",
      index: Math.min(...target.cells.map((cell) => cell.rowIndex)),
    }));
  }

  insertTableColumn(where: "left" | "right" = "right"): void {
    this.runTableOp((target) => ({
      type: "insertColumn",
      index:
        where === "left"
          ? Math.min(...target.cells.map((cell) => cell.colIndex))
          : Math.max(...target.cells.map((cell) => cell.colIndex + Math.max(1, cell.colSpan) - 1)) + 1,
    }));
  }

  deleteTableColumn(): void {
    this.runTableOp((target) => ({
      type: "deleteColumn",
      index: Math.min(...target.cells.map((cell) => cell.colIndex)),
    }));
  }

  deleteTable(): void {
    const target = this.selectedTable();
    if (!target) {
      return;
    }
    const document = this.documentOf(target.story);
    if (!document) {
      return;
    }
    let node = document.words.head;
    while (node) {
      if (node.data.kind === "table" && node.data.table === target.table) {
        this.selection.setRange(
          new SelRange(
            target.story,
            new CaretPos(target.story, node, false),
            new CaretPos(target.story, node, true),
          ),
        );
        this.history.do(new DeleteCommand(this, "backward"));
        return;
      }
      node = node.next;
    }
  }

  mergeTableCells(): void {
    this.runTableOp((target) => ({ type: "merge", cells: target.cells }));
  }

  splitTableCell(): void {
    this.runTableOp((target) => ({ type: "split", cell: target.cells[0] }));
  }

  applyTableLayout(action: TableLayoutAction): void {
    if (action.type === "gridlines") {
      this.draw.showTableGridlines = !this.draw.showTableGridlines;
      this.onSelectionChange(true);
      return;
    }
    const target = this.selectedTable();
    const availability = action.type === "direction" && action.vertical ? "direction:vertical" : action.type;
    if (!target || inspectTableLayout(target, this.draw.showTableGridlines).disabled.includes(availability)) return;
    if (action.type !== "draw-table" && action.type !== "erase-table") this.tableDraw.cancel();
    switch (action.type) {
      case "draw-table":
      case "erase-table":
        this.cancelFormatPainter();
        this.textBoxDraw.cancel();
        this.tableDraw.toggle(action.type);
        return;
      case "insert-above": return this.insertTableRow("above");
      case "insert-below": return this.insertTableRow("below");
      case "insert-left": return this.insertTableColumn("left");
      case "insert-right": return this.insertTableColumn("right");
      case "delete-table": return this.deleteTable();
      case "merge": return this.mergeTableCells();
      case "split-cells": return this.splitTableCell();
      case "split-selection":
        if ([action.rows, action.columns].every((count) => Number.isInteger(count) && count >= 1 && count <= 12)
          && action.rows * action.columns > 1) {
          return this.runTableOp(({ cells }) => ({ type: "splitInto", cell: cells[0], rows: action.rows, columns: action.columns }));
        }
        return;
      case "delete-row":
        return this.runTableOp(({ cells }) => ({ type: "deleteRows", indexes: tableAxes(cells).rows }));
      case "delete-column":
        return this.runTableOp(({ cells }) => ({ type: "deleteColumns", indexes: tableAxes(cells).columns }));
      case "select":
        return this.selectTableScope(target, action.scope);
      case "formula": {
        if (!TABLE_FUNCTIONS.includes(action.operation) || !TABLE_DIRECTIONS.includes(action.direction)) return;
        const cell = target.cells[0];
        const caret = this.selection.caret();
        if (caret?.story.slot !== "cell" || caret.story.cell !== cell) return;
        const formulaNode = [caret.node, caret.node?.pre].find((node) =>
          node?.data.block?.field === "FORMULA" && !node.data.isEnterChar());
        if (this.selection.isCollapsed() && formulaNode) {
          this.selection.setRange(new SelRange(caret.story,
            new CaretPos(caret.story, formulaNode, false), new CaretPos(caret.story, formulaNode, true)));
        }
        const result = tableFormula(target.table, cell, action.operation, action.direction);
        this.history.do(new InsertObjectCommand(this, { type: "formula", instruction: `=${action.operation}(${action.direction})`, result }));
        return;
      }
    }

    const host = this.relayout.findCellHost(target.cells[0]);
    if (!host) return;
    if (action.type === "convert" || action.type === "split-table") {
      const document = this.documentOf(target.story);
      const node = this.tableWord(target);
      if (!document || !node) return;
      if (action.type === "split-table") {
        this.history.do(new SplitTableCommand(this, document, target.story, host.paragraph, node, tableAxes(target.cells).rows[0]));
      } else if (action.type === "convert") {
        this.selection.setRange(new SelRange(target.story, new CaretPos(target.story, node, false), new CaretPos(target.story, node, true)));
        this.history.do(new InsertCommand(this, tablePlainText(target.table, action.separator)));
      }
      return;
    }
    const option = action.type === "properties" || action.type === "align" || action.type === "margins" || action.type === "repeat-header" || action.type === "direction"
      ? action.type : undefined;
    const before = snapTableMetrics(target.table, option);
    const width = this.relayout.constraints(target.story).contentWidth;
    if (applyTableDimensions(target, action, width)) {
      const after = snapTableMetrics(target.table, option);
      this.history.do(new TableMetricCommand(this, target.table, target.story, host.paragraph, before, after));
    }
  }

  private tableWord(target: TableTarget) {
    let node = this.documentOf(target.story)?.words.head;
    while (node && (node.data.kind !== "table" || node.data.table !== target.table)) node = node.next;
    return node;
  }

  private selectTableScope(target: TableTarget, scope: "cell" | "row" | "column" | "table"): void {
    const { cells, table, story } = target;
    if (scope === "table") {
      const node = this.tableWord(target);
      if (node) this.selection.setFlow(new CaretPos(story, node, false), new CaretPos(story, node, true));
      else this.selection.useRanges(cellsInReadingOrder(table).map((cell) => this.tableCellRange(cell)));
    } else {
      const { rows, columns } = tableAxes(cells);
      const selected = scope === "cell" ? cells : cellsInReadingOrder(table).filter((cell) => scope === "row"
        ? rows.some((i) => i >= cell.rowIndex && i < cell.rowIndex + cell.rowSpan)
        : columns.some((i) => i >= cell.colIndex && i < cell.colIndex + cell.colSpan));
      this.selection.useRanges(selected.map((cell) => this.tableCellRange(cell)));
    }
    this.input.focus();
    this.onSelectionChange();
  }

  private tableCellRange(cell: TableCell): SelRange {
    const { story, start, end } = this.selectionText.cellContentRange(cell);
    return new SelRange(story, start, end, "cell");
  }

  applyLink(raw: string): void {
    const link = parseLinkInput(raw);
    if (!link || !this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new HyperlinkCommand(this, link));
  }

  clearLink(): void {
    if (!this.body?.document || this.selection.isEmpty()) {
      return;
    }
    this.history.do(new HyperlinkCommand(this, undefined));
  }

  beginComment(): void {
    if (this.readOnly) return;
    if (this.commentDraft) {
      this.commentMargin.focusDraft();
      return;
    }
    if (!this.body?.document) return;
    if (this.selection.isEmpty()) this.placeCaret();
    const anchor = this.selection.caret();
    if (!anchor || !this.hit.caretBox(anchor, this.hitContext())) return;

    const { ranges, primary, flow } = this.selection;
    this.commentDraft = { ranges: ranges.slice(), primary, flow };
    this.commentMargin.setSavedVisible(true);
    this.commentMargin.openDraft(anchor, (text) => this.submitCommentDraft(text), () => this.closeCommentDraft());
    this.layout();
    this.commentMargin.focusDraft();
  }

  private submitCommentDraft(text: string): boolean {
    if (this.readOnly) return false;
    const draft = this.commentDraft;
    const model = this.body?.document;
    if (!draft || !model) return false;
    const positions = draft.flow ? [draft.flow.anchor, draft.flow.focus] :
      draft.ranges.flatMap(({ start, end }) => [start, end]);
    if (!positions.every((pos) => this.commentPositionExists(pos))) return false;

    const { ranges, primary, flow } = this.selection;
    Object.assign(this.selection, draft);
    const command = new CommentCommand(this, text);
    if (!command.canApply()) {
      Object.assign(this.selection, { ranges, primary, flow });
      return false;
    }
    const count = model.comments.length;
    this.history.do(command);
    if (model.comments.length === count) {
      Object.assign(this.selection, { ranges, primary, flow });
      return false;
    }
    this.closeCommentDraft();
    return true;
  }

  private commentPositionExists({ story, node }: CaretPos): boolean {
    if (story.slot === "cell" && !this.relayout.findCellHost(story.cell)) return false;
    const words = this.documentOf(story)?.words;
    return !!words && (!node || words.head === node || node.pre?.next === node);
  }

  private closeCommentDraft(): void {
    this.commentDraft = undefined;
    if (this.commentMargin.closeDraft()) this.layout(false);
    this.paint();
    this.input.focus();
  }

  addFootnote(text: string, kind: NoteKind = "footnote"): void {
    if (!this.body?.document || !text.trim()) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    const pos = this.referenceCaret();
    if (pos && (pos.story.slot === "body" || (pos.story.slot === "cell" && this.flowOwner(pos)?.story.slot === "body"))) {
      this.history.do(new FootnoteCommand(this, text, kind));
    }
  }

  reviewState() {
    this.reviewHasRevisions ??= this.searchStories().some(({ document }) =>
      !!document.paragraphs.each(({ data }) => data.blocks.some((block) => !!block.revision)));
    return {
      hasComments: !!this.body?.document?.comments.length,
      commentsVisible: this.commentMargin.savedVisible,
      canDeleteComment: !!this.currentCommentId(),
      hasRevisions: this.reviewHasRevisions,
      canResolveRevision: this.reviewHasRevisions && selectedRevisions(this).length > 0,
      trackingRevisions: this.trackingRevisions(),
    };
  }

  trackingRevisions(): boolean {
    return !!this.body?.document?.trackRevisions;
  }

  toggleTrackRevisions(): void {
    if (this.readOnly) return;
    const document = this.body?.document;
    if (!document) return;
    document.trackRevisions = !document.trackRevisions;
    this.typingRevision = undefined;
    this.invalidateFind();
    this.paintSelection();
    this.notifyStatus("content");
    this.input.focus();
    for (const handler of this.uiListeners) handler();
  }

  recordRevision(kind: RevisionMark["kind"], pos?: CaretPos): RevisionMark | undefined {
    const document = this.body?.document;
    if (!document?.trackRevisions) return undefined;
    if (kind === "ins" && this.typingRevision && pos?.node) {
      const adjacent = pos.after ? pos.node : pos.node.pre;
      if (adjacent && adjacent.data.paragraph === pos.node.data.paragraph && !adjacent.data.isEnterChar() &&
        sameRevision(adjacent.data.block?.revision, this.typingRevision)) return this.typingRevision;
    }
    if (this.nextRevisionNumber === undefined) {
      const ids = new Set<string>();
      for (const { document: story } of this.searchStories()) {
        story.paragraphs.each(({ data }) => {
          for (const block of data.blocks) if (block.revision) ids.add(block.revision.id);
        });
      }
      this.nextRevisionNumber = Number(nextReviewId([...ids]));
    }
    const revision = {
      kind,
      id: String(this.nextRevisionNumber++),
      author: document.props.creator || "我",
      date: new Date().toISOString(),
    };
    if (kind === "ins") this.typingRevision = revision;
    return revision;
  }

  toggleComments(): void {
    this.commentMargin.setSavedVisible(!this.commentMargin.savedVisible);
    this.layout();
  }

  navigateComment(direction: ReviewDirection): void {
    const id = adjacentComment(
      this.stories(), this.selection.caret(), direction, this.commentMargin.savedAnchors(), this.currentCommentId(),
    );
    if (!id) return;
    if (!this.commentMargin.savedVisible) this.toggleComments();
    this.showComment(id);
    this.commentMargin.reveal(id);
  }

  deleteComment(): void {
    const model = this.body?.document;
    const id = this.currentCommentId();
    if (!model || !id) return;
    this.history.do(new DeleteCommentCommand(this, model, this.searchStories(), id, this.commentMargin.anchorFor(id)));
  }

  private currentCommentId(): string | undefined {
    const block = this.selection.caret()?.node?.data.block;
    const id = this.commentMargin.selectedId ?? block?.commentRef ?? block?.commentIds?.at(-1);
    return id && this.body?.document?.comments.some((comment) => comment.id === id) ? id : undefined;
  }

  navigateRevision(direction: ReviewDirection): void {
    const range = adjacentRevision(this.stories(), this.selection.caret(), direction, !this.selection.isCollapsed());
    if (range) {
      this.selection.setRange(range);
      this.onSelectionChange();
    }
  }

  acceptRevision(): void {
    this.resolveRevision("accept");
  }

  rejectRevision(): void {
    this.resolveRevision("reject");
  }

  private resolveRevision(action: "accept" | "reject"): void {
    const targets = selectedRevisions(this);
    if (targets.length) this.history.do(new RevisionCommand(this, action, targets));
  }

  showComment(id: string): void {
    const anchor = this.commentMargin.anchorFor(id);
    if (anchor) {
      this.selection.collapse(anchor);
      this.onSelectionChange();
    } else {
      this.revealReview((block) => !!block.commentIds?.includes(id) || block.commentRef === id);
    }
    this.commentMargin.select(id);
  }

  showNote(id: string, kind: NoteKind = "footnote"): void {
    this.revealReview((block) => (kind === "footnote" ? block.footnoteId : block.endnoteId) === id);
  }

  referenceState() {
    const document = this.body?.document;
    const pos = this.selection.caret();
    const targets = document ? referenceTargets(document) : [];
    const paragraph = pos?.node?.data.paragraph;
    return {
      hasToc: !!document?.paragraphs.each(({ data }) => isTocStart(data)),
      hasBibliography: !!document?.paragraphs.each(({ data }) => data.bibliography?.start),
      outlineLevel: document && paragraph ? outlineLevelOf(paragraph, document.styles) ?? 10 : 10,
      canOutline: pos?.story.slot === "body" && !!paragraph && !paragraph.isTable && !paragraph.toc && !paragraph.bibliography,
      canInsertField: !pos || (!!pos.node && pos.node.data.kind !== "table" && !paragraph?.toc && !paragraph?.bibliography),
      canAddNote: !pos || ((pos.story.slot === "body" || pos.story.slot === "cell") && !paragraph?.toc && !paragraph?.bibliography && !paragraph?.isTable),
      sources: document?.citationSources ?? [],
      style: document?.citationStyle ?? "APA" as const,
      targets: targets.map((item) => ({ id: item.paragraph.id, caption: item.caption, text: item.text })),
      footnotes: document?.footnotes ?? [],
      endnotes: document?.endnotes ?? [],
      captionKind: this.selectedTable() || pos?.node?.data.kind === "table" ? "Table" as const : "Figure" as const,
    };
  }

  setTocLevel(level: number): void {
    const target = this.selectedParagraphTarget();
    if (target?.story.slot !== "body" || ![1, 2, 3, 4, 5, 6, 7, 8, 9, 10].includes(level)) return;
    const paragraphs = target.paragraphs.filter((paragraph) => !paragraph.toc && !paragraph.bibliography && !paragraph.isTable);
    if (paragraphs.length) this.history.do(new OutlineLevelCommand(this, paragraphs, level));
  }

  setCitationStyle(style: CitationStyle): void {
    const document = this.body?.document;
    if (!document || style === document.citationStyle) return;
    this.history.do(new CitationCommand(this, document, this.searchStories(), style, document.citationSources));
  }

  insertCitation(source: string | CitationDetails): boolean {
    const document = this.body?.document;
    const pos = this.referenceCaret();
    if (!document || !pos) return false;
    const existing = typeof source === "string" ? document.citationSources.find((item) => item.tag === source) : undefined;
    const draft = typeof source !== "string" ? source : undefined;
    if (!existing && !draft?.title.trim()) return false;
    const tag = existing?.tag ?? this.nextCitationTag(document);
    const citation = existing ?? { ...draft!, tag, title: draft!.title.trim() };
    const sources = existing ? document.citationSources : [...document.citationSources, citation];
    const text = citationText(citation, document.citationStyle, sources);
    const field = new InsertReferenceField(this, pos, text, "CITATION", 'CITATION "' + tag.replace(/"/g, "") + '" \\l 2052');
    if (existing) this.history.do(field);
    else this.history.do(new CitationCommand(this, document, this.searchStories(), document.citationStyle, sources, field));
    this.input.focus();
    return true;
  }

  private nextCitationTag(document: Document): string {
    const tags = new Set(document.citationSources.map((item) => item.tag));
    let id = tags.size + 1;
    while (tags.has("Ref" + id)) id += 1;
    return "Ref" + id;
  }

  insertBibliography(): boolean {
    const document = this.body?.document;
    if (!document) return false;
    const cited = new Set<string>();
    for (const { document: story } of this.searchStories()) {
      story.paragraphs.each(({ data }) => {
        for (const block of data.blocks) {
          const tag = block.field === "CITATION" && block.revision?.kind !== "del" && citationTag(block.fieldInstr ?? "");
          if (tag) cited.add(tag);
        }
      });
    }
    const sources = document.citationSources.filter(({ tag }) => cited.has(tag)).sort((a, b) =>
      a.author.localeCompare(b.author) || a.year.localeCompare(b.year) || a.title.localeCompare(b.title));
    if (!sources.length) return false;
    const current = document.paragraphs.toArray();
    const start = current.findIndex((paragraph) => paragraph.bibliography?.start);
    const end = start < 0 ? -1 : current.findIndex((paragraph, index) => index >= start && paragraph.bibliography?.end);
    const replacing = end >= start && start >= 0;
    const rows = this.referenceParagraphs(document, sources.map((source) => [
      referenceBlock(bibliographyText(source, document.citationStyle, document.citationSources)),
    ]));
    rows.forEach((row, index) => { row.bibliography = { start: index === 0, end: index === rows.length - 1 }; });
    const title = referenceBlock(this.documentLocale === "en" ? "Bibliography" : "参考文献");
    title.style = { bold: true, fontSizePx: 18 };
    if (!replacing) {
      const heading = new Paragraph(rows[rows.length - 1].id + 1);
      heading.blocks = [title];
      heading.attrs = { before: "180", after: "100", keepNext: "1" };
      heading.bibliography = { start: false, end: false };
      rows.unshift(heading);
    }
    this.history.do(new InsertReferenceParagraphs(
      this, document, replacing ? current[start - 1] ?? null : this.referenceParagraph(),
      rows, [], replacing ? current.slice(start, end + 1) : [],
    ));
    this.input.focus();
    return true;
  }

  insertCaption(kind: CaptionKind, text: string): boolean {
    const document = this.body?.document;
    if (!document || !text.trim()) return false;
    const anchor = this.referenceParagraph();
    let index = 1;
    document.paragraphs.each(({ data }) => {
      if (captionKind(data) === kind) index += 1;
      return data === anchor;
    });
    this.addReferenceParagraphs(document, anchor, [[
      referenceBlock((this.documentLocale === "en" ? kind : CAPTION_LABELS[kind]) + " "),
      referenceBlock(String(index), "SEQ", "SEQ " + kind + " \\* ARABIC"),
      referenceBlock(" " + text.trim()),
    ]]);
    return true;
  }

  insertFigureList(): boolean {
    const document = this.body?.document;
    if (!document) return false;
    const targets = referenceTargets(document).filter(({ caption }) => caption);
    if (!targets.length) return false;
    const title = referenceBlock(this.documentLocale === "en" ? "Table of Figures" : "图表目录");
    title.style = { bold: true, fontSizePx: 18 };
    const marks: BookmarkAddition[] = [];
    const items = targets.map(({ paragraph, text }) => {
      const target = this.referenceBookmark(paragraph);
      if (target.add) marks.push(target.add);
      return [
        referenceBlock(text, "REF", "REF " + target.name + " \\h"), referenceBlock("\t"),
        referenceBlock(this.referencePage(paragraph), "PAGEREF", "PAGEREF " + target.name + " \\h"),
      ];
    });
    const paragraphs = this.referenceParagraphs(document, [[title], ...items]);
    paragraphs[0].attrs = { before: "180", after: "100", keepNext: "1" };
    for (const item of paragraphs.slice(1)) {
      item.attrs.tabs = [{ posPx: Math.max(24, this.pageSetup.at(this.pageForBandEntry()).contentWidth - 4), val: "right", leader: "dot" }];
    }
    this.history.do(new InsertReferenceParagraphs(this, document, this.referenceParagraph(), paragraphs, marks));
    this.input.focus();
    return true;
  }

  insertCrossReference(id: number, kind: CrossReferenceKind): boolean {
    const document = this.body?.document;
    const pos = this.referenceCaret();
    const target = document && referenceTargets(document).find(({ paragraph }) => paragraph.id === id);
    if (!target || !pos || pos.node?.data.paragraph === target.paragraph) return false;
    const bookmark = this.referenceBookmark(target.paragraph);
    const field = kind === "page" ? "PAGEREF" : "REF";
    const text = kind === "page" ? this.referencePage(target.paragraph) : target.text;
    this.history.do(new InsertReferenceField(this, pos, text, field, field + " " + bookmark.name + " \\h", bookmark.add));
    this.input.focus();
    return true;
  }

  private referenceBookmark(paragraph: Paragraph): { name: string; add?: BookmarkAddition } {
    const existing = paragraph.bookmarks.find((name) => /^[_\p{L}][\p{L}\p{N}_]*$/u.test(name));
    if (existing) return { name: existing };
    const base = "_HoRef" + paragraph.id;
    let name = base;
    for (let i = 2; this.findBookmark(name); i += 1) name = base + "_" + i;
    return { name, add: { paragraph, name } };
  }

  private referencePage(paragraph: Paragraph): string {
    const line = paragraph.lines[0];
    const page = line?.pageIndex ?? Math.floor((line?.top ?? 0) / this.pageSetup.contentHeight);
    const label = this.labelAt(page);
    return formatPageNumber(label.pageNumber, label.fmt);
  }

  private referenceCaret(): CaretPos | undefined {
    if (this.selection.isEmpty()) this.placeCaret();
    const pos = this.selection.caret();
    if (!pos?.node || pos.node.data.kind === "table" || pos.node.data.paragraph?.toc || pos.node.data.paragraph?.bibliography) return undefined;
    return pos.after && pos.node.data.isEnterChar() ? new CaretPos(pos.story, pos.node) : pos;
  }

  private referenceParagraph(): Paragraph | null {
    const table = this.selectedTable();
    const tableHost = table && this.relayout.findCellHost(table.cells[0]);
    if (tableHost?.parent.slot === "body") return tableHost.paragraph;
    const picture = this.selectedPicture();
    if (picture?.story.slot === "body") return picture.paragraph;
    const pos = this.selection.caret();
    const paragraph = pos?.story.slot === "body" ? pos.node?.data.paragraph : undefined;
    if (paragraph?.toc) {
      let end = paragraph;
      while (end.getNextParagraph()?.toc) end = end.getNextParagraph()!;
      return end;
    }
    if (paragraph?.bibliography) {
      let end = paragraph;
      while (!end.bibliography?.end && end.getNextParagraph()?.bibliography) end = end.getNextParagraph()!;
      return end;
    }
    return paragraph ?? this.body?.document?.paragraphs.tail?.data ?? null;
  }

  private addReferenceParagraphs(document: Document, anchor: Paragraph | null, blocks: Block[][], bookmarks: BookmarkAddition[] = []): void {
    this.history.do(new InsertReferenceParagraphs(this, document, anchor, this.referenceParagraphs(document, blocks), bookmarks));
    this.input.focus();
  }

  private referenceParagraphs(document: Document, blocks: Block[][]): Paragraph[] {
    const id = document.nextParagraphId();
    return blocks.map((items, index) => {
      const paragraph = new Paragraph(id + index);
      paragraph.blocks = items;
      return paragraph;
    });
  }

  insertToc(): void {
    if (!this.body?.document) {
      return;
    }
    this.history.do(new TocCommand(this, this.documentLocale === "en" ? "Table of Contents" : "目录"));
  }

  insertPageNumber(): void {
    if (!this.body?.document) return;
    if (this.bandEdit) this.insertBandField("PAGE");
    else this.history.do(new HeaderFooterCommand(this, "page"));
  }

  insertTable(rows = 3, cols = 3): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new InsertObjectCommand(this, { type: "table", rows, cols }));
  }

  editHeader(): void {
    this.openBand("header", this.activeBandPage() ?? this.pageForBandEntry());
  }

  editFooter(): void {
    this.openBand("footer", this.activeBandPage() ?? this.pageForBandEntry());
  }

  moveBand(direction: -1 | 1): void {
    const edit = this.bandEdit;
    if (!edit) return;
    const page = this.adjacentBandPage(direction);
    if (page >= 0) this.openBand(edit.slot, page);
  }

  closeBand(point?: { x: number; y: number }): void {
    if (!this.bandEdit) return;
    const returnCaret = this.bandReturn;
    const page = this.activeBandPage();
    this.bandEdit = undefined;
    this.bandReturn = undefined;
    const origin = page == null ? undefined : this.pageOrigins()[page];
    const setup = this.pageSetup.at(page ?? 0);
    const target = point ?? (origin && {
      x: origin.x + setup.contentLeft(),
      y: origin.y + (setup.contentTop() + setup.contentBottom()) / 2,
    });
    const ctx = this.hitContext();
    const hit = target && this.hit.hit(target.x, target.y, ctx);
    const click = hit && this.flowOwner(hit)?.story.slot === "body" ? hit : undefined;
    const previous = !point && returnCaret ? this.hit.caretBox(returnCaret, ctx) : undefined;
    const caret = previous && (!origin || this.pageAtWorld(previous.y) === page) ? returnCaret : click;
    if (caret) this.selection.collapse(caret);
    else this.placeCaret();
    this.input.clearPending();
    this.input.resetColumn();
    this.onSelectionChange(true);
  }

  toggleBandBody(): void {
    if (!this.bandEdit) return;
    this.bandBodyVisible = !this.bandBodyVisible;
    this.paint();
    this.notifyUi();
  }

  toggleBandLink(): void {
    const target = this.bandTarget();
    if (!target || target.sectionIndex === 0) return;
    this.history.do(new HeaderFooterCommand(this, { kind: "link" }, target));
  }

  setBandDistance(slot: BandSlot, pixels: number): void {
    const target = this.bandTarget();
    if (!target || !Number.isFinite(pixels) || pixels < 0 || pixels >= (this.currentSection()?.pageHeightPx ?? this.pageSetup.height) / 2) return;
    if (Math.abs(this.bandDistance(slot, target.sectionIndex) - pixels) < 1 / 15) return;
    this.history.do(new HeaderFooterCommand(this, { kind: "distance", pixels }, { ...target, slot }));
  }

  insertBandDate(): void {
    if (!this.bandEdit) return;
    const date = new Intl.DateTimeFormat(this.documentLocale, { dateStyle: "short", timeStyle: "short" }).format(new Date());
    this.history.do(new InsertCommand(this, date));
  }

  insertBandField(field: PageNumberField): void {
    const page = this.activeBandPage();
    const caret = this.selection.primaryRange()?.normalized().end ?? this.selection.caret();
    if (page == null || !caret?.node) return;
    const text = fieldValues(this.labelAt(page))[field];
    this.history.do(new InsertReferenceField(this, caret, text, field, field));
  }

  insertColumnBreak(): void {
    if (!this.pageLayoutState()?.canBreak) return;
    this.history.do(new InsertObjectCommand(this, { type: "pageBreak", kind: "column" }));
    this.notifyUi();
  }

  insertPageBreak(): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new InsertObjectCommand(this, { type: "pageBreak" }));
  }

  insertCoverPage(template: CoverTemplateId): void {
    const document = this.body?.document;
    if (document && document.paragraphs.head?.data.coverTemplate !== template) {
      this.history.do(new CoverPageCommand(this, template, this.pageSetup.contentHeight));
    }
  }

  removeCoverPage(): void {
    if (this.body?.document?.paragraphs.head?.data.coverTemplate) {
      this.history.do(new CoverPageCommand(this, undefined, this.pageSetup.contentHeight));
    }
  }

  drawTextBox(direction: TextBoxDirection): void {
    if (this.body?.document) {
      this.cancelFormatPainter();
      this.tableDraw.cancel();
      this.textBoxDraw.start(direction);
      this.input.focus();
    }
  }

  private textBoxPageAt(x: number, y: number): Rect | undefined {
    for (const [index, origin] of this.pageOrigins().entries()) {
      const setup = this.pageSetup.at(index);
      const bounds = new Rect(origin.x + setup.contentLeft(), origin.y + setup.contentTop(), setup.contentWidth, setup.contentHeight);
      if (bounds.contains(x, y)) {
        return bounds;
      }
    }
    return undefined;
  }

  private placeTextBox(direction: TextBoxDirection, bounds: Rect): void {
    const ctx = this.hitContext();
    const point = this.hit.worldToStory(bounds.x, bounds.y, ctx);
    if (!point) {
      return;
    }
    const anchor = this.hit.bodyAnchorAt(bounds.x, bounds.y, ctx);
    this.history.do(new InsertTextBoxCommand(this, direction, new Rect(point.x, point.y, bounds.width, bounds.height), anchor));
  }

  insertBlankPage(): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new InsertObjectCommand(this, { type: "blankPage" }));
  }

  async insertPictureFile(file: File): Promise<void> {
    if (this.readOnly) return;
    const model = this.body?.document;
    if (!model) return;
    try {
      const setup = this.pageSetup.at(this.pageForBandEntry());
      const drawing = await drawingFromFile(file, setup.contentWidth, setup.contentHeight);
      if (this.body?.document === model) this.insertPicture(drawing);
    } catch (error) {
      if (this.body?.document === model) this.onPictureReadError?.(error);
    }
  }

  applyPictureWrap(wrap: PictureWrap): void {
    const hit = this.selectedPicture();
    if (!hit) {
      return;
    }
    this.commitPictureChange(hit, () => applyPictureWrap(hit.drawing, wrap, this.pictureOffset(hit)));
  }

  applyPicturePlace(place: PicturePlace): void {
    const hit = this.selectedPicture();
    if (!hit) {
      return;
    }
    this.commitPictureChange(hit, () => applyPicturePlace(hit.drawing, place));
  }

  applyPictureSize(widthPx: number, heightPx: number, lockAspect: boolean): void {
    const hit = this.selectedPicture();
    if (!hit) {
      return;
    }
    this.commitPictureChange(hit, () => applyPictureSize(hit.drawing, widthPx, heightPx, lockAspect));
  }

  applyPictureAppearance(action: PictureAppearanceAction): void {
    const hit = this.selectedPicture();
    if (!hit || hit.drawing.shape || !hit.drawing.url) return;
    this.commitPictureChange(hit, () => applyPictureAppearance(hit.drawing, action));
  }

  async replacePictureFile(file: File, target: Drawing | undefined): Promise<boolean> {
    const hit = this.selectedPicture();
    if (!hit || hit.drawing !== target || hit.drawing.shape || !hit.drawing.url) return false;
    const original = hit.drawing.url;
    try {
      const setup = this.pageSetup.at(this.pageAtWorld(hit.y));
      const image = await drawingFromFile(file, setup.contentWidth, setup.contentHeight);
      if (this.readOnly || hit.drawing.url !== original || !this.pictureStillThere(hit)) return false;
      this.commitPictureChange(hit, () => {
        const { drawing } = hit;
        const crop = centeredPictureCrop(image.width, image.height, drawing.width / drawing.height);
        drawing.url = image.url;
        drawing.sourceUrl = image.sourceUrl;
        drawing.embeddedPicture = undefined;
        const appearance = { ...drawing.pictureAppearance, crop: isPictureCrop(crop) && Object.values(crop).some(Boolean) ? crop : undefined };
        drawing.pictureAppearance = Object.values(appearance).some((value) => value !== undefined) ? appearance : undefined;
      });
      return true;
    } catch {
      return false;
    }
  }

  async applyPicturePixels(action: "compress" | "remove-background"): Promise<boolean> {
    const hit = this.selectedPicture();
    if (!hit || hit.drawing.shape || !canEditPicturePixels(hit.drawing.url) || !canEditPicturePixels(hit.drawing.sourceUrl ?? hit.drawing.url)) return false;
    const original = hit.drawing.url;
    try {
      const url = await editPicturePixels(hit.drawing, action);
      if (this.readOnly || !url || hit.drawing.url !== original || !this.pictureStillThere(hit)) return false;
      this.commitPictureChange(hit, () => {
        hit.drawing.url = url;
        hit.drawing.sourceUrl = url;
      });
      return true;
    } catch {
      return false;
    }
  }

  applyTextBoxFormat(change: TextBoxFormat): void {
    const selected = this.selectedPicture();
    const shape = selected?.drawing.shape;
    if (!selected || !shape) {
      return;
    }
    const command = new TextBoxFormatCommand(this, shape, selected.story, selected.paragraph, change);
    if (command.changed()) {
      this.history.do(command);
    }
  }

  applyLayerOrder(action: LayerOrderAction): void {
    const hit = this.selectedPicture();
    if (!hit) {
      return;
    }
    const document = this.documentOf(hit.story);
    if (!document) {
      return;
    }
    const entries = collectAnchoredEntries(document);
    if (!entries.some((entry) => entry.drawing === hit.drawing)) {
      entries.push({ drawing: hit.drawing, paragraph: hit.paragraph });
    }
    const before = entries.map((entry) => snapPicture(entry.drawing));
    applyLayerOrder(document, hit.drawing, action, this.pictureOffset(hit));
    const batch: DrawingBatchEntry[] = entries.map((entry, index) => ({
      drawing: entry.drawing,
      paragraph: entry.paragraph,
      before: before[index],
      after: snapPicture(entry.drawing),
    }));
    before.forEach((snap, index) => restorePicture(entries[index].drawing, snap));
    const command = new DrawingBatchCommand(this, hit.story, batch);
    if (command.changed()) {
      this.history.do(command);
    }
    this.refreshPictureFocus(hit);
  }

  applyAlign(action: AlignAction, reference: AlignReference): void {
    const hit = this.selectedPicture();
    if (!hit) {
      return;
    }
    this.commitPictureChange(hit, () => applyDrawingAlign(hit.drawing, action, reference, this.pictureOffset(hit)));
  }

  applyDistribute(axis: DistributeAction): void {
    const hit = this.selectedPicture();
    if (!hit) {
      return;
    }
    const document = this.documentOf(hit.story);
    if (!document) {
      return;
    }
    const candidates = this.distributeCandidates(document, hit);
    const changes = distributeAnchoredDrawings(candidates, axis);
    if (!changes.length) {
      return;
    }
    const ctx = this.hitContext();
    const pictures = this.hit.pictures(ctx);
    const batch: DrawingBatchEntry[] = [];
    for (const change of changes) {
      const box = pictures.find((item) => item.drawing === change.drawing);
      if (!box) {
        continue;
      }
      const before = snapPicture(change.drawing);
      this.applyPictureOffset(box, before, change.dx, change.dy);
      const after = snapPicture(change.drawing);
      restorePicture(change.drawing, before);
      batch.push({ drawing: change.drawing, paragraph: change.paragraph, before, after });
    }
    const command = new DrawingBatchCommand(this, hit.story, batch);
    if (command.changed()) {
      this.history.do(command);
    }
    this.refreshPictureFocus(hit);
  }

  applyRotate(action: RotateAction): void {
    const hit = this.selectedPicture();
    if (!hit) {
      return;
    }
    this.commitPictureChange(hit, () => applyRotateAction(hit.drawing, action));
  }

  toggleSelectionPane(): void {
    this.setSelectionPaneOpen(!this.selectionPane.isOpen());
  }

  setSelectionPaneOpen(open: boolean): void {
    if (this.selectionPane.isOpen() === open) {
      return;
    }
    this.selectionPane.setOpen(open);
    this.layout();
    this.notifyUi();
  }

  setReadOnly(active: boolean, focus = false): void {
    if (active === this.readOnly) return;
    this.readOnly = active;
    this.input.setReadOnly(active);
    this.contextMenu.menu.dismiss();
    this.commentMargin.hideDraft(active);
    if (active) {
      // A drag can already have changed the preview before its undo command exists.
      this.pictureTransform.detach();
      this.tableResize.detach();
      this.textBoxDraw.cancel();
      this.tableDraw.cancel();
      this.cancelFormatPainter();
      this.setFocusMode(false);
      this.closeBand();
      this.setSelectionPaneOpen(false);
    } else {
      this.pictureTransform.attach(this.root);
      this.tableResize.attach(this.root);
    }
    this.syncShowMarks();
    this.syncRulerVisibility();
    this.resizeViewport();
    this.notifyUi();
    if (focus) this.input.focus();
  }

  scrollForReading(key: string, shift: boolean): boolean {
    if (!this.readOnly) return false;
    const page = Math.max(1, this.root.clientHeight - 36);
    switch (key) {
      case "Home": this.root.scrollTop = 0; break;
      case "End": this.root.scrollTop = this.root.scrollHeight; break;
      case "ArrowUp": this.root.scrollTop -= 40; break;
      case "ArrowDown": this.root.scrollTop += 40; break;
      case "ArrowLeft": this.root.scrollLeft -= 40; break;
      case "ArrowRight": this.root.scrollLeft += 40; break;
      case "PageUp": this.root.scrollTop -= page; break;
      case "PageDown": this.root.scrollTop += page; break;
      case " ": this.root.scrollTop += shift ? -page : page; break;
      default: return false;
    }
    return true;
  }

  viewState() {
    return {
      navigationOpen: this.navigationPane.isOpen(),
      readOnly: this.readOnly,
      focusMode: this.focusMode,
      ruler: this.showRuler,
      grid: this.showPageGrid,
      zoom: this.viewport.zoom || 1,
      zoomMode: this.zoomMode,
    };
  }

  setNavigationOpen(open: boolean, tab?: NavigationTab, focusSearch = false): void {
    if (open && this.focusMode) this.setFocusMode(false);
    if (this.navigationPane.isOpen() === open && !tab && !focusSearch) return;
    const changed = this.navigationPane.isOpen() !== open;
    this.navigationPane.setOpen(open, tab, focusSearch);
    if (changed) this.resizeViewport();
    this.syncNavigation(true);
    this.notifyUi();
    if (!open) this.input.focus();
  }

  toggleNavigationPane(): void {
    this.setNavigationOpen(!this.navigationPane.isOpen());
  }

  openNavigationSearch(): void {
    this.setNavigationOpen(true, "results", true);
  }

  showNavigationHeadings(): void {
    this.setNavigationOpen(true, "headings");
  }

  togglePageGrid(): void {
    this.showPageGrid = !this.showPageGrid;
    this.paint();
    this.notifyUi();
  }

  toggleRuler(): void {
    this.showRuler = !this.showRuler;
    this.syncRulerVisibility();
    this.resizeViewport();
    this.notifyUi();
  }

  private syncRulerVisibility(): void {
    const visible = this.showRuler && !this.focusMode && !this.readOnly;
    this.stageFrame.classList.toggle("has-rulers", visible);
    this.ruler.setVisible(visible);
  }

  setFocusMode(active: boolean): void {
    if (this.focusMode === active) return;
    this.focusMode = active;
    this.hostEl.closest(".ho-word-app")?.classList.toggle("is-focus-mode", active);
    this.hostEl.classList.toggle("is-focused-view", active);
    this.exitFocus.hidden = !active;
    this.syncRulerVisibility();
    this.resizeViewport();
    this.notifyUi();
    this.input.focus();
  }

  resizeViewport(): void {
    const top = this.viewport.scrollY / (this.viewport.zoom || 1);
    const target = this.navigationScroll?.top === this.viewport.scrollY ? this.navigationScroll.page : undefined;
    this.layout(false);
    if (target) this.positionNavigationPage(target);
    else this.root.scrollTop = top * (this.viewport.zoom || 1);
    this.paint();
  }

  private jumpToPage(page: number): void {
    this.positionNavigationPage(page);
    this.paint();
  }

  private positionNavigationPage(page: number): void {
    const zoom = this.viewport.zoom || 1;
    const top = TOP_PAD + this.pageSetup.paperStart(page - 1);
    this.root.scrollTop = Math.max(0, top * zoom - Math.max(0, (this.root.clientHeight - this.pageSetup.at(page - 1).height * zoom) / 2));
    this.navigationScroll = { page, top: this.root.scrollTop };
  }

  private jumpFromNavigation(paragraph: Paragraph): void {
    this.navigationScroll = undefined;
    const line = paragraph.lines[0];
    if (line?.startNode?.data.paragraph === paragraph) {
      this.selection.collapse(new CaretPos({ slot: "body" }, line.startNode));
    } else if (!this.jumpToParagraph(paragraph)) return;
    this.root.scrollTop = Math.max(0, this.headingTop(paragraph) * this.viewport.zoom - 24);
    this.onSelectionChange();
  }

  private headingTop(paragraph: Paragraph): number {
    const line = paragraph.lines[0];
    if (!line) return Infinity;
    const pageHeight = this.pageSetup.contentHeight;
    const page = line.pageIndex ?? Math.floor(line.top / pageHeight);
    return TOP_PAD + this.pageSetup.paperStart(page) +
      this.pageSetup.at(page).contentTop() + line.top - this.pageSetup.storyStart(page);
  }

  private syncNavigation(force = false): void {
    if (!this.navigationPane.isOpen() || this.focusMode) return;
    const top = this.viewport.cssToWorld(0, 36).y;
    const changed = force || top !== this.lastNavigationY;
    this.lastNavigationY = top;
    const headings = this.navigationPane.headingList();
    let low = 0;
    let high = changed ? headings.length : 0;
    while (low < high) {
      const mid = Math.floor((low + high) / 2);
      if (this.headingTop(headings[mid].paragraph) <= top) low = mid + 1;
      else high = mid;
    }
    this.navigationPane.viewportChanged(this.viewportPage(), changed ? headings[low - 1]?.paragraph ?? null : undefined);
  }

  private searchFromNavigation(text: string): FindHit[] {
    this.navigationSearch = true;
    const hits = this.ensureHits({ text, matchCase: false });
    this.findIndex = -1;
    this.paintSelection();
    return hits;
  }

  private navigationResultLocation(hit: FindHit): string | undefined {
    const labels = { cell: "表格", textbox: "文本框", header: "页眉", footer: "页脚" } as const;
    if (hit.story.slot !== "body") return t(labels[hit.story.slot]);
    const paragraph = hit.start.data.paragraph;
    for (const line of paragraph?.lines ?? []) {
      let node = line.startNode;
      for (let offset = 0; node && offset < line.length; offset += 1, node = node.next) {
        if (node !== hit.start) continue;
        const page = (line.pageIndex ?? Math.floor(line.top / this.pageSetup.contentHeight)) + 1;
        return t(paragraph?.toc ? "目录 · 第 {page} 页" : "第 {page} 页", { page });
      }
    }
    return undefined;
  }

  private clearNavigationSearch(): void {
    if (this.navigationSearch) this.closeFind();
  }

  private distributeCandidates(document: Document, hit: PictureBox) {
    const anchors = document.anchors.filter((anchor) => anchor.paragraph && !anchor.drawing.hidden);
    if (hit.story.slot !== "body") {
      return anchors;
    }
    const pageH = Math.max(1, this.pageSetup.contentHeight);
    const current = anchors.find((anchor) => anchor.drawing === hit.drawing);
    if (!current) {
      return anchors;
    }
    const targetPage = current.pageOn(pageH);
    const onPage = anchors.filter((anchor) => anchor.pageOn(pageH) === targetPage);
    return onPage.length >= 3 ? onPage : anchors;
  }

  private canDistributeSelection(picture: PictureBox | null): boolean {
    if (!picture) {
      return false;
    }
    const document = this.documentOf(picture.story);
    if (!document) {
      return false;
    }
    return this.distributeCandidates(document, picture).length >= 3;
  }

  private selectionPaneItems(): SelectionPaneItem[] {
    const pictures = this.hit.pictures(this.hitContext(), true);
    const selected = this.selectedPicture();
    const total = pictures.length;
    const items: SelectionPaneItem[] = [];
    for (let i = total - 1; i >= 0; i -= 1) {
      const box = pictures[i];
      items.push({
        box,
        label: selectionPaneLabel(box.drawing, i + 1),
        selected: selected?.drawing === box.drawing,
        hidden: !!box.drawing.hidden,
        canReorder: box.drawing.position === "anchor",
      });
    }
    return items;
  }

  private selectFromPane(box: PictureBox): void {
    if (box.drawing.hidden) {
      this.toggleDrawingVisibility(box);
      if (box.drawing.hidden) {
        return;
      }
    }
    this.selectPicture(box);
  }

  private toggleDrawingVisibility(box: PictureBox): void {
    this.commitPictureChange(box, () => {
      box.drawing.hidden = !box.drawing.hidden || undefined;
    });
    if (box.drawing.hidden && this.pictureFocus?.drawing === box.drawing) {
      this.pictureFocus = null;
      this.onSelectionChange();
    }
  }

  private setAllDrawingsVisibility(hidden: boolean): void {
    const pictures = this.hit.pictures(this.hitContext(), true);
    const byStory = new Map<Document, { story: StoryRef; entries: DrawingBatchEntry[] }>();
    for (const box of pictures) {
      if (!!box.drawing.hidden === hidden) {
        continue;
      }
      const doc = this.documentOf(box.story);
      if (!doc) {
        continue;
      }
      const before = snapPicture(box.drawing);
      const after: PictureSnap = { ...before, hidden: hidden || undefined };
      const group = byStory.get(doc) ?? { story: box.story, entries: [] };
      group.entries.push({ drawing: box.drawing, paragraph: box.paragraph, before, after });
      byStory.set(doc, group);
    }
    for (const group of byStory.values()) {
      const cmd = new DrawingBatchCommand(this, group.story, group.entries);
      if (cmd.changed()) {
        this.history.do(cmd);
      }
    }
    if (hidden && this.pictureFocus?.drawing.hidden) {
      this.pictureFocus = null;
    }
    this.onSelectionChange();
  }

  private moveDrawingOrderFromPane(box: PictureBox, direction: "up" | "down"): void {
    this.selectPicture(box);
    this.applyLayerOrder(direction === "up" ? "bringForward" : "sendBackward");
  }

  insertPicture(drawing: Drawing): void {
    if (!this.body?.document) {
      return;
    }
    if (this.selection.isEmpty()) {
      this.placeCaret();
    }
    this.history.do(new InsertObjectCommand(this, { type: "picture", drawing }));
  }

  toggleTitlePage(): void {
    if (!this.body?.document) {
      return;
    }
    this.history.do(new HeaderFooterCommand(this, "title", this.bandTarget(), this.bandEdit?.pageInSection));
  }

  toggleEvenOdd(): void {
    if (!this.body?.document) {
      return;
    }
    this.history.do(new HeaderFooterCommand(this, "even", this.bandTarget(), this.bandEdit?.pageInSection));
  }

  formatState(caption: string): RibbonState {
    const pos = this.selection.caret();
    const pending = this.input.pendingStyle();
    const anchor = this.selection.flow?.anchor ?? this.selection.primaryRange()?.start;
    const backward = !!pos && !!anchor && pos.compare(anchor) < 0;
    const before = pos?.node?.pre;
    const node = backward
      ? (pos.after ? pos.node?.next ?? pos.node : pos.node)
      : (!pos?.after && (before?.data.paragraph === pos?.node?.data.paragraph || !this.selection.isCollapsed())
          ? before ?? pos?.node
          : pos?.node);
    const run = mergeRunStyle(node?.data.getStyle(), pending);
    const family = run ? resolveFontFamily(run, node?.data.intChar ?? 0) : "宋体";
    const selected = this.selectedTable();
    const paraTarget = selected ? null : this.selectedParagraphTarget();
    const picture = this.selectedPicture();
    const shape = picture?.drawing.shape;
    const activeParagraph = node?.data.paragraph;
    const attrs = activeParagraph?.attrs;
    const ownerDoc = pos ? this.documentOf(pos.story) : this.body?.document;
    const bodyDoc = this.body?.document;
    const numbering = ownerDoc?.numbering ?? bodyDoc?.numbering;
    return {
      fontFamily: family,
      fontSizePt: Math.round(pxToPt(run.fontSizePx ?? DEFAULT_FONT_SIZE) * 2) / 2,
      bold: !!run.bold,
      italic: !!run.italic,
      underline: !!run.underline && run.underline !== "none",
      strike: !!run.strike,
      color: run.color ?? "auto",
      highlight: run.backgroundColor ?? run.highlight ?? "none",
      shading: !!run.backgroundColor && !run.highlight,
      enclosed: !!node?.data.block?.enclosed,
      asianLayout: !!node?.data.block?.asianLayout,
      showMarks: this.showMarks,
      paraShading: selected
        ? (selected.cells[0]?.fill ?? "none")
        : paragraphShadingHex(activeParagraph?.attrs.shading),
      align: attrs?.textAlign ?? "left",
      indent: indentPreset(attrs),
      canIndentLess: (attrs?.leftChars ?? 0) > 0 || (attrs?.leftTwip ?? 0) > 0,
      lineSpacing: spacingPreset(attrs),
      paraGap: gapPreset(attrs),
      vertAlign: run.vertAlign,
      paragraphStyle: bodyDoc ? activeParagraphStyle(bodyDoc.styles, attrs) : undefined,
      characterStyle: bodyDoc ? activeCharacterStyle(bodyDoc.styles, run.characterStyleId) : undefined,
      listLevel: listLevelOf(activeParagraph),
      bulletGlyph: numbering ? bulletGlyphOf(numbering, activeParagraph) : undefined,
      documentBullets: bodyDoc ? documentBullets(bodyDoc.numbering, bodyDoc) : [],
      numberingFormat: numbering ? numberingPresetOf(numbering, activeParagraph) : undefined,
      documentNumberings: bodyDoc ? documentNumberings(bodyDoc.numbering, bodyDoc) : [],
      currentList: numbering ? currentListPreview(numbering, activeParagraph) : undefined,
      multilevelId: numbering ? activeMultilevelPresetId(numbering, activeParagraph) : undefined,
      link: linkLabel(pos?.node?.data.block?.link),
      notes: (this.body?.document?.footnotes ?? []).map((note) => ({ id: note.id, text: note.text })),
      canUndo: this.history.canUndo(),
      canRedo: this.history.canRedo(),
      hasDoc: !!this.body?.document,
      coverTemplate: bodyDoc?.paragraphs.head?.data.coverTemplate,
      drawingTextBox: this.textBoxDraw.direction,
      caption,
      inTable: !!selected,
      tableLayout: selected ? { ...inspectTableLayout(selected, this.draw.showTableGridlines), drawing: this.tableDraw.mode } : undefined,
      inPicture: !!picture,
      pictureIsTextBox: !!shape?.text,
      pictureImageUrl: picture && !shape ? picture.drawing.url : undefined,
      pictureAppearance: picture && !shape ? picture.drawing.pictureAppearance : undefined,
      pictureDescription: picture && !shape ? picture.drawing.description : undefined,
      pictureCanEditPixels: !!picture && !shape && canEditPicturePixels(picture.drawing.url) && canEditPicturePixels(picture.drawing.sourceUrl ?? picture.drawing.url),
      textBoxFormat: shape ? textBoxFormat(shape) : undefined,
      pictureWrap: picture ? pictureWrapOf(picture.drawing) : undefined,
      picturePlace: picture ? picturePlaceOf(picture.drawing) : undefined,
      pictureWidth: picture?.drawing.width,
      pictureHeight: picture?.drawing.height,
      pictureLock: picture ? picture.drawing.lockAspect !== false : undefined,
      selectionPaneOpen: this.selectionPane.isOpen(),
      pictureCanDistribute: this.canDistributeSelection(picture),
      pictureRotation: picture?.drawing.rotation ?? 0,
      pictureFlipH: !!picture?.drawing.flipH,
      pictureFlipV: !!picture?.drawing.flipV,
      borderPen: { ...this.borderPen },
      borderFlags: selected
        ? this.borderApplier.inspect(selected.cells, selected.table)
        : paraTarget
          ? inspectParagraphBorders(paraTarget.paragraphs)
          : undefined,
      titlePg: this.currentSection()?.titlePg ?? false,
      evenAndOdd: this.body?.document?.evenAndOddHeaders ?? false,
      band: this.bandControls(),
      formatPainter: this.formatPainterMode,
    };
  }

  private runTableOp(
    op: (target: { table: Table; cells: TableCell[]; story: StoryRef }) => ConstructorParameters<typeof TableStructureCommand>[4],
  ): void {
    const target = this.selectedTable();
    if (!target) {
      return;
    }
    this.history.do(new TableStructureCommand(this, target.table, target.story, target.cells[0], op(target)));
  }

  private onDoubleClick = (event: MouseEvent): void => {
    if (this.formatPainterMode !== "off" || !this.body?.document) return;
    const point = this.clientToWorld(event.clientX, event.clientY);
    const band = this.hit.locateBand(point.x, point.y, this.hitContext());
    if (band) {
      event.preventDefault();
      this.openBand(band.slot, band.pageIndex, point);
    } else if (this.bandEdit) {
      const index = this.pageAtWorld(point.y);
      const origin = this.pageOrigins()[index];
      const setup = this.pageSetup.at(index);
      if (origin && point.x >= origin.x && point.x <= origin.x + setup.width &&
        point.y >= origin.y + setup.contentTop() && point.y <= origin.y + setup.contentBottom()) {
        event.preventDefault();
        this.closeBand(point);
      }
    }
  };

  private openBand(slot: BandSlot, page: number, point?: { x: number; y: number }): void {
    if (this.readOnly) return;
    const document = this.body?.document;
    if (!document || page < 0 || page >= this.pageCount) return;
    if (!this.bandEdit) this.bandReturn = this.selection.caret() ?? undefined;
    const label = this.labelAt(page);
    this.bandEdit = { slot, sectionIndex: label.sectionIndex, pageInSection: label.pageInSection };
    this.pictureFocus = null;
    this.input.resetColumn();
    this.input.clearPending();
    const target = this.bandTarget();
    if (target && !hasBandSource(document, target)) this.history.do(new HeaderFooterCommand(this, slot, target));
    const active = this.activeBandPage() ?? page;
    const info = this.bandAt(slot, active);
    const head = info.editor?.document?.words.head;
    const hit = point && active === page ? this.hit.hit(point.x, point.y, this.hitContext()) : null;
    if (hit || head) this.selection.collapse(hit ?? new CaretPos({ slot, kind: info.type, sectionIndex: info.sectionIndex }, head ?? null, false));
    this.onSelectionChange(true);
  }

  private pageAtWorld(y: number): number {
    return this.pageSetup.pageAtY(y - TOP_PAD, this.pageCount);
  }

  private pageForBandEntry(): number {
    const caret = this.caretWorld();
    return this.pageAtWorld(caret?.y ?? (this.root.scrollTop + this.root.clientHeight / 2) / (this.viewport.zoom || 1));
  }

  private activeBandPage(): number | undefined {
    const edit = this.bandEdit;
    if (!edit) return undefined;
    const index = this.pageLabels.findIndex((label) => label.sectionIndex === edit.sectionIndex && label.pageInSection === edit.pageInSection);
    if (index >= 0) return index;
    const first = this.pageLabels.findIndex((label) => label.sectionIndex === edit.sectionIndex);
    return first < 0 ? undefined : first;
  }

  private bandTarget(): BandTarget | undefined {
    const edit = this.bandEdit;
    const page = this.activeBandPage();
    if (!edit || page == null) return undefined;
    return { slot: edit.slot, sectionIndex: edit.sectionIndex, type: this.bandAt(edit.slot, page).type };
  }

  private adjacentBandPage(direction: -1 | 1): number {
    const section = this.bandEdit?.sectionIndex;
    if (section == null) return -1;
    if (direction > 0) return this.pageLabels.findIndex((label) => label.sectionIndex > section);
    for (let index = this.pageLabels.length - 1; index >= 0; index -= 1) {
      const previous = this.pageLabels[index].sectionIndex;
      if (previous < section) return this.pageLabels.findIndex((label) => label.sectionIndex === previous);
    }
    return -1;
  }

  activeBandFocus(): StoryRef | undefined {
    const target = this.bandTarget();
    return target && { slot: target.slot, kind: target.type, sectionIndex: target.sectionIndex };
  }

  private bandControls(): RibbonState["band"] {
    const target = this.bandTarget();
    if (!target) return undefined;
    const { slot, sectionIndex, type } = target;
    const section = this.body?.document?.sections[sectionIndex];
    return {
      slot, showBody: this.bandBodyVisible,
      previous: this.adjacentBandPage(-1) >= 0,
      next: this.adjacentBandPage(1) >= 0,
      linkAvailable: !!section && sectionIndex > 0,
      linked: !!section && sectionIndex > 0 && bandInheritance(section, slot).has(type),
      headerDistance: this.bandDistance("header", sectionIndex),
      footerDistance: this.bandDistance("footer", sectionIndex),
    };
  }

  tableMenuState(): { canMerge: boolean; canSplit: boolean; canDeleteRow: boolean; canDeleteCol: boolean } | null {
    const target = this.selectedTable();
    if (!target) {
      return null;
    }
    const only = target.cells.length === 1 ? target.cells[0] : null;
    return {
      canMerge: canMergeCells(target.cells),
      canSplit: !!only && (only.rowSpan > 1 || only.colSpan > 1),
      canDeleteRow: target.table.rows.length > 1,
      canDeleteCol: this.tableColumnCount(target.table) > 1,
    };
  }

  textMenuState(): TextMenuState {
    const state = this.formatState("");
    return {
      bold: state.bold,
      italic: state.italic,
      underline: state.underline,
      strike: state.strike,
      superscript: state.vertAlign === "superscript",
      subscript: state.vertAlign === "subscript",
      align: state.align,
      lineSpacing: state.lineSpacing,
      style: state.paragraphStyle,
      canIndentLess: state.canIndentLess,
      hasLink: !!state.link,
      link: state.link,
      hasList: state.listLevel != null,
    };
  }

  requestFind(replace: boolean): void {
    this.findRequest?.(replace);
  }

  onFindRequest(handler: (replace: boolean) => void): void {
    this.findRequest = handler;
  }

  currentPictureWrap(): PictureWrap | null {
    const picture = this.selectedPicture();
    return picture ? pictureWrapOf(picture.drawing) : null;
  }

  selectedPicture(): PictureBox | null {
    if (this.pictureFocus && !this.pictureFocus.drawing.hidden && this.pictureStillThere(this.pictureFocus)) {
      return this.livePicture(this.pictureFocus) ?? this.pictureFocus;
    }
    return this.pictureFromRange();
  }

  private pictureFromRange(): PictureBox | null {
    const range = this.selection.primaryRange()?.normalized();
    if (!range || range.collapsed() || range.start.node !== range.end.node) {
      return null;
    }
    const node = range.start.node;
    const drawing = node?.data.drawing;
    const paragraph = node?.data.paragraph;
    if (!node || node.data.kind !== "drawing" || !drawing || !paragraph || node.data.block?.math) {
      return null;
    }
    return (
      this.hit.pictures(this.hitContext()).find((item) => item.drawing === drawing) ?? {
        drawing,
        paragraph,
        story: range.story,
        node,
        x: 0,
        y: 0,
        width: drawing.width,
        height: drawing.height,
        behind: false,
      }
    );
  }

  private removeSelectedPicture(): boolean {
    const hit = this.selectedPicture();
    if (!hit) {
      return false;
    }
    const document = this.documentOf(hit.story);
    if (!document) {
      return false;
    }
    if (hit.drawing.position === "anchor" && hit.drawing.shape?.text) {
      const index = hit.paragraph.blocks.findIndex((block) => block.drawing === hit.drawing);
      if (index < 0) {
        return false;
      }
      this.pictureFocus = null;
      const node = hit.paragraph.lines[0]?.startNode ?? document.words.head;
      this.selection.collapse(new CaretPos(hit.story, node));
      this.history.do(new RemoveAnchoredDrawingCommand(this, hit.story, hit.paragraph, hit.paragraph.blocks[index], index));
      this.onSelectionChange();
      return true;
    }
    if (hit.drawing.position === "anchor") {
      hit.drawing.position = "inline";
      hit.drawing.anchorSet = undefined;
      syncPictureStream(document, hit.paragraph, hit.drawing);
    }
    const node = hit.node && hit.node.data.drawing === hit.drawing ? hit.node : findDrawingNode(document, hit.drawing);
    if (!node) {
      return false;
    }
    this.pictureFocus = null;
    this.holdingPicture = true;
    this.selection.setRange(
      new SelRange(hit.story, new CaretPos(hit.story, node, false), new CaretPos(hit.story, node, true)),
    );
    this.holdingPicture = false;
    this.history.do(new DeleteCommand(this, "backward"));
    return true;
  }

  private selectPicture(box: PictureBox): void {
    this.holdingPicture = true;
    this.pictureFocus = box;
    if (box.node) {
      this.selection.setRange(
        new SelRange(box.story, new CaretPos(box.story, box.node, false), new CaretPos(box.story, box.node, true)),
      );
    } else if (box.drawing.shape?.text) {
      this.selection.clear();
      this.setPendingRunStyle(undefined);
    }
    this.onSelectionChange();
    this.holdingPicture = false;
  }

  private previewPictureResize(box: PictureBox, start: PictureSnap, handle: Parameters<typeof resizedPicture>[1], dx: number, dy: number, lockAspect: boolean): void {
    const next = resizedPicture(start, handle, dx, dy, lockAspect, minimumTextBoxSize(box.drawing), start.rotation ?? 0);
    restorePicture(box.drawing, start);
    box.drawing.width = next.width;
    box.drawing.height = next.height;
    if (start.position === "anchor") {
      this.applyPictureOffset(box, start, next.deltaX, next.deltaY);
    }
    this.reflowPicture(box);
  }

  private previewPictureRotate(box: PictureBox, start: PictureSnap, angle: number): void {
    restorePicture(box.drawing, start);
    box.drawing.rotation = angle || undefined;
    this.reflowPicture(box);
  }

  private previewPictureMove(box: PictureBox, start: PictureSnap, dx: number, dy: number): void {
    if (!canDragPicture(box.story, start.position)) {
      return;
    }
    this.pictureMovePreview = { ...box, x: box.x + dx, y: box.y + dy };
    if (this.pictureMoveFrame === null) {
      this.pictureMoveFrame = window.requestAnimationFrame(() => {
        this.pictureMoveFrame = null;
        this.paintSelection();
      });
    }
  }

  private cancelPictureMoveFrame(): void {
    if (this.pictureMoveFrame !== null) {
      window.cancelAnimationFrame(this.pictureMoveFrame);
      this.pictureMoveFrame = null;
    }
  }

  private clearPictureMovePreview(): PictureBox | null {
    this.cancelPictureMoveFrame();
    const preview = this.pictureMovePreview;
    this.pictureMovePreview = null;
    return preview;
  }

  private bodyPictureDrop(box: PictureBox, target: PictureBox) {
    const origins = this.pageOrigins();
    const centerY = target.y + target.height / 2;
    const index = this.pageAtWorld(centerY + this.pageSetup.pageGap / 2);
    const setup = this.pageSetup.at(index);
    const page = origins[index];
    const angle = drawingRotationRadians(target.drawing);
    const halfHeight = (Math.abs(Math.sin(angle)) * target.width + Math.abs(Math.cos(angle)) * target.height) / 2;
    // 先选整页，再把旋转后的实际图框移入纸张。
    const inset = Math.min(halfHeight, setup.height / 2);
    const center = Math.max(inset, Math.min(setup.height - inset, centerY - page.y));
    const top = Math.max(0, center - target.height / 2);
    let paragraph = box.paragraph;
    const firstTop = paragraph.lines[0]?.top ?? 0;
    const anchorPage = paragraph.lines[0]?.pageIndex ?? Math.floor(firstTop / setup.contentHeight);
    const nearPageStart = box.drawing.position === "inline" && anchorPage === index && index > 0 &&
      firstTop - this.pageSetup.storyStart(index) < box.height;
    if (anchorPage !== index || nearPageStart) {
      // 页首的高内嵌图离开字流后，原段落可能回到前一页。
      const referenceTop = nearPageStart ? Math.max(top, setup.contentTop() + box.height) : top;
      let distance = Infinity;
      for (const line of this.body?.lines ?? []) {
        const candidate = line.paragraph;
        if (line.type || !candidate || candidate.lines[0] !== line ||
          (nearPageStart && candidate === box.paragraph) ||
          (line.pageIndex ?? Math.floor(line.top / setup.contentHeight)) !== index) {
          continue;
        }
        const lineY = setup.contentTop() + line.top - this.pageSetup.storyStart(index);
        const delta = Math.abs(referenceTop - lineY);
        if (delta < distance) {
          distance = delta;
          paragraph = candidate;
        }
      }
    }
    return { paragraph, page: { index, height: setup.height }, left: target.x - page.x, top, y: page.y + top };
  }

  private commitPicture(box: PictureBox, before: PictureSnap): void {
    const preview = this.clearPictureMovePreview();
    if (preview) {
      const dx = preview.x - box.x;
      if (Math.hypot(dx, preview.y - box.y) < 0.5) {
        this.paintSelection();
        return;
      }
      const landing = box.story.slot === "body" ? this.bodyPictureDrop(box, preview) : undefined;
      const y = landing?.y ?? preview.y;
      const dy = y - box.y;
      const anchor = before.anchorSet;
      const keepParagraphAnchor = landing && landing.paragraph === box.paragraph &&
        before.position === "anchor" && anchor?.topFrom === "paragraph" && anchor.wrapType === "none" &&
        landing.top >= this.pageSetup.at(landing.page.index).contentTop() && landing.top < this.pageSetup.at(landing.page.index).contentBottom() &&
        (box.paragraph.lines[0]?.pageIndex ?? Math.floor((box.paragraph.lines[0]?.top ?? 0) / this.pageSetup.contentHeight)) === landing.page.index;
      const drop = keepParagraphAnchor ? undefined : landing;
      this.applyPictureOffset(box, before, dx, dy);
      if (drop && box.drawing.anchorSet) {
        Object.assign(box.drawing.anchorSet, { leftFrom: "page", topFrom: "page", left: drop.left, top: drop.top });
      }
      const after = snapPicture(box.drawing);
      restorePicture(box.drawing, before);
      const target = { ...preview, y, paragraph: drop?.paragraph ?? preview.paragraph, node: undefined };
      this.holdingPicture = true;
      this.pictureFocus = target;
      try {
        this.history.do(new PictureTransformCommand(this, box.drawing, box.story, box.paragraph, before, after, drop));
      } finally {
        this.holdingPicture = false;
      }
      this.refreshPictureFocus(target);
      return;
    }
    const after = snapPicture(box.drawing);
    if (samePicture(before, after)) {
      return;
    }
    restorePicture(box.drawing, before);
    this.history.do(new PictureTransformCommand(this, box.drawing, box.story, box.paragraph, before, after));
    this.refreshPictureFocus(box);
  }

  private revertPicture(box: PictureBox, before: PictureSnap): void {
    if (this.clearPictureMovePreview()) {
      this.paintSelection();
      return;
    }
    restorePicture(box.drawing, before);
    this.reflowPicture(box);
    this.refreshPictureFocus(box);
  }

  private commitPictureChange(hit: PictureBox, mutate: () => void): void {
    if (this.readOnly) return;
    const before = snapPicture(hit.drawing);
    mutate();
    const after = snapPicture(hit.drawing);
    if (samePicture(before, after)) {
      restorePicture(hit.drawing, after);
      return;
    }
    restorePicture(hit.drawing, before);
    this.history.do(new PictureTransformCommand(this, hit.drawing, hit.story, hit.paragraph, before, after));
    this.refreshPictureFocus(hit);
  }

  private applyPictureOffset(box: PictureBox, start: PictureSnap, dx: number, dy: number): void {
    const anchor = start.anchorSet;
    if (anchor?.leftFrom === "page" && anchor.topFrom === "page" &&
      !anchor.leftAlign && !anchor.topAlign && !anchor.simplePosition) {
      box.drawing.anchorSet = { ...anchor, left: (anchor.left ?? 0) + dx, top: (anchor.top ?? 0) + dy };
      return;
    }
    const offset = this.pictureOffset(box);
    const left = anchor?.leftFrom === "column" && !anchor.leftAlign && !anchor.simplePosition ? anchor.left ?? offset.left : offset.left;
    const top = anchor?.topFrom === "paragraph" && !anchor.topAlign && !anchor.simplePosition ? anchor.top ?? offset.top : offset.top;
    const wrapType = anchor?.wrapType ?? (box.drawing.shape?.text ? "none" : "square");
    const gap = wrapType === "none" ? 0 : PICTURE_WRAP_GAP;
    box.drawing.position = "anchor";
    box.drawing.anchorSet = {
      ...anchor,
      wrapType,
      wrapSide: anchor?.wrapSide ?? "both",
      distLeft: anchor?.distLeft ?? gap,
      distRight: anchor?.distRight ?? gap,
      distTop: anchor?.distTop ?? gap,
      distBottom: anchor?.distBottom ?? gap,
      leftFrom: "column",
      topFrom: "paragraph",
      left: left + dx,
      top: top + dy,
      leftAlign: undefined,
      topAlign: undefined,
      simplePosition: undefined,
    };
  }

  private pictureOffset(hit: PictureBox): { left: number; top: number } {
    if (hit.anchorOffset) {
      return hit.anchorOffset;
    }
    const first = hit.paragraph.lines[0];
    const ctx = this.hitContext();
    if (hit.story.slot === "header" || hit.story.slot === "footer") {
      const page = this.pageAtWorld(hit.y);
      const origin = ctx.origins[page];
      if (origin) {
        return {
          left: hit.x - origin.x - ctx.pageSetup.at(page).contentLeft(),
          top: hit.y - origin.y - this.bandAt(hit.story.slot, page).top - (first?.top ?? 0),
        };
      }
    }
    const paragraphOrigin = first ? this.hit.lineOrigin(first, hit.story, ctx) : null;
    return pictureWrapOffset(hit, paragraphOrigin, this.hit.worldToStory(hit.x, hit.y, ctx), first?.top ?? 0);
  }

  private reflowPicture(box: PictureBox): void {
    const document = this.documentOf(box.story);
    if (document) {
      syncPictureStream(document, box.paragraph, box.drawing);
    }
    this.relayout.apply(new EditImpact(box.story, [box.paragraph]));
    this.paint();
  }

  private refreshPictureFocus(box: PictureBox): void {
    this.selectPicture(this.livePicture(box) ?? { ...box, node: undefined });
  }

  private pictureStillThere(box: PictureBox): boolean {
    const document = this.documentOf(box.story);
    if (!document) {
      return false;
    }
    return document.paragraphs.toArray().some((paragraph) => paragraph.blocks.some((block) => block.drawing === box.drawing));
  }

  private livePicture(box: PictureBox): PictureBox | null {
    let nearest: PictureBox | null = null;
    for (const candidate of this.hit.pictures(this.hitContext())) {
      if (candidate.drawing === box.drawing && (!nearest || Math.abs(candidate.y - box.y) < Math.abs(nearest.y - box.y))) {
        nearest = candidate;
      }
    }
    return nearest;
  }

  private tableColumnCount(table: Table): number {
    const spanned = table.rows.reduce(
      (max, row) => Math.max(max, row.cells.reduce((col, cell) => Math.max(col, cell.colIndex + cell.colSpan), 0)),
      0,
    );
    return Math.max(table.columns.length, table.columnWidths.length, spanned, 1);
  }

  private syncShowMarks(): void {
    if (this.body) {
      this.body.showMarks = this.showMarks && !this.readOnly;
    }
    for (const story of this.stories()) {
      const editor = this.editorOf(story.story);
      if (editor) {
        editor.showMarks = this.showMarks && !this.readOnly;
      }
    }
  }

  private selectedParagraphTarget(): { story: StoryRef; paragraphs: Paragraph[] } | null {
    const range = this.selection.primaryRange()?.normalized();
    if (!range) {
      return null;
    }
    const document = this.documentOf(range.story);
    if (!document) {
      return null;
    }
    const startPara = range.start.node?.data.paragraph;
    const endPara = range.end.node?.data.paragraph;
    if (!startPara) {
      return null;
    }
    if (range.collapsed() || !endPara || startPara === endPara) {
      return startPara.isTable ? null : { story: range.story, paragraphs: [startPara] };
    }
    const all = document.paragraphs.toArray();
    const i0 = all.indexOf(startPara);
    const i1 = all.indexOf(endPara);
    if (i0 < 0 || i1 < i0) {
      return startPara.isTable ? null : { story: range.story, paragraphs: [startPara] };
    }
    const list = all.slice(i0, i1 + 1).filter((paragraph) => !paragraph.isTable);
    return list.length ? { story: range.story, paragraphs: list } : null;
  }

  private selectedTable(): { table: Table; cells: TableCell[]; story: StoryRef } | null {
    const flow = this.selection.flow;
    if (flow && !flow.anchor.equals(flow.focus)) {
      const anchorNode = flow.anchor.node;
      if (anchorNode && anchorNode === flow.focus.node && anchorNode.data.kind === "table" && anchorNode.data.table) {
        const cells = cellsInReadingOrder(anchorNode.data.table);
        if (!cells.length) {
          return null;
        }
        const host = this.relayout.findCellHost(cells[0]);
        return { table: anchorNode.data.table, cells, story: host?.parent ?? flow.anchor.story };
      }
      const owner = this.flowOwner(flow.anchor) ?? this.flowOwner(flow.focus);
      if (owner) {
        const cover = coverFlow(owner.document, owner.story, flow.anchor, flow.focus);
        if (
          cover.tables.length > 0 &&
          cover.ranges.length === 0 &&
          cover.fullCells.length === 0 &&
          cover.tables.every((entry, idx) => idx === 0 || tableContainsTable(cover.tables[0].table, entry.table))
        ) {
          const item = cover.tables[0];
          const cells = cellsInReadingOrder(item.table);
          if (!cells.length) {
            return null;
          }
          const host = this.relayout.findCellHost(cells[0]);
          return { table: item.table, cells, story: host?.parent ?? item.story };
        }
        if (cover.tables.length === 0 && cover.ranges.every((range) => range.story.slot === "cell")) {
          const cells: TableCell[] = [...cover.fullCells];
          for (const range of cover.ranges) {
            if (range.story.slot === "cell") {
              cells.push(range.story.cell);
            }
          }
          const unique = [...new Set(cells)];
          if (unique.length) {
            const table = this.hit.findTable(unique[0], this.hitContext());
            if (table && tableHasDirectCells(table, unique)) {
              const host = this.relayout.findCellHost(unique[0]);
              return { table, cells: unique, story: host?.parent ?? { slot: "body" } };
            }
          }
        }
      }
      return null;
    }
    const cells: TableCell[] = [];
    for (const range of this.selection.ranges) {
      if (range.story.slot === "cell") {
        cells.push(range.story.cell);
      }
    }
    if (!cells.length) {
      return null;
    }
    const table = this.hit.findTable(cells[0], this.hitContext());
    if (!table || !tableHasDirectCells(table, cells)) {
      return null;
    }
    const host = this.relayout.findCellHost(cells[0]);
    return { table, cells: [...new Set(cells)], story: host?.parent ?? { slot: "body" } };
  }

  pendingRunStyle(): RunStyle | undefined {
    return this.input.pendingStyle();
  }

  setPendingRunStyle(style: RunStyle | undefined): void {
    this.input.setPendingStyle(style);
  }

  onUi(handler: (revealTableLayout?: boolean) => void): () => void {
    this.uiListeners.push(handler);
    return () => {
      const index = this.uiListeners.indexOf(handler);
      if (index >= 0) {
        this.uiListeners.splice(index, 1);
      }
    };
  }

  onStatusChange(handler: (change: StatusChange) => void): () => void {
    this.statusListeners.add(handler);
    return () => this.statusListeners.delete(handler);
  }

  viewportPage(): number {
    if (this.navigationScroll?.top === this.root.scrollTop && this.navigationScroll.page <= this.pageCount) {
      return this.navigationScroll.page;
    }
    this.navigationScroll = undefined;
    const center = this.viewport.cssToWorld(0, this.draw.cssHeight / 2).y;
    return this.pageAtWorld(center + this.pageSetup.pageGap / 2) + 1;
  }

  private notifyStatus(change: StatusChange): void {
    for (const handler of this.statusListeners) {
      handler(change);
    }
  }

  onSave(handler: () => void): () => void {
    this.saveListeners.push(handler);
    return () => {
      const index = this.saveListeners.indexOf(handler);
      if (index >= 0) {
        this.saveListeners.splice(index, 1);
      }
    };
  }

  requestSave(): void {
    for (const handler of this.saveListeners) {
      handler();
    }
  }

  setZoom(zoom: number): void {
    this.zoomMode = "manual";
    this.changeViewZoom(zoom);
  }

  fitView(mode: "width" | "page"): void {
    this.zoomMode = mode;
    this.changeViewZoom(this.fitZoom() ?? (this.viewport.zoom || 1));
  }

  private changeViewZoom(zoom: number): void {
    const next = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, zoom || 1));
    const prev = this.viewport.zoom || 1;
    if (Math.abs(next - prev) < 0.001) {
      this.notifyUi();
      return;
    }
    const width = this.root.clientWidth;
    const height = this.root.clientHeight;
    const oldOriginX = this.pageOriginX();
    const anchor = this.viewport.cssToWorld(width / 2, height / 2);
    this.viewport.zoom = next;
    const originShift = this.pageOriginX() - oldOriginX;
    this.layout(false);
    this.root.scrollLeft = Math.max(0, (anchor.x + originShift) * next - width / 2);
    this.root.scrollTop = Math.max(0, anchor.y * next - height / 2);
    this.paint();
    for (const handler of this.uiListeners) {
      handler();
    }
  }

  async print(): Promise<void> {
    const model = this.body?.document;
    const urls = new Set<string>();
    for (const { document } of collectStories(this.stories())) {
      document.paragraphs.each(({ data: paragraph }) => {
        for (const { drawing } of paragraph.blocks) {
          if (drawing?.url && !drawing.hidden && !drawing.shape) {
            urls.add(drawing.url);
          }
        }
      });
    }
    await Promise.all([...urls].map((url) => imageCache.decode(url)));
    if (this.body?.document !== model) {
      return;
    }
    await printImages(this.renderPrintImages(), this.pageSetup);
  }

  findNext(query: FindQuery): FindStatus {
    this.navigationSearch = false;
    return this.moveFind(query, 1);
  }

  findPrev(query: FindQuery): FindStatus {
    this.navigationSearch = false;
    return this.moveFind(query, -1);
  }

  replaceMatch(query: FindQuery, replacement: string): FindStatus {
    this.navigationSearch = false;
    const hits = this.ensureHits(query);
    if (!hits.length) {
      this.findIndex = -1;
      this.paintSelection();
      return { index: 0, total: 0, replaced: 0 };
    }
    let index = this.findIndex;
    if (index < 0 || index >= hits.length) {
      index = indexAtOrAfter(hits, this.selection.caret(), this.searchStories().map((item) => item.story));
    }
    const hit = hits[index];
    this.history.do(new ReplaceCommand(this, [hit], replacement));
    return this.landAfterReplace(query, 1);
  }

  replaceAllMatches(query: FindQuery, replacement: string): FindStatus {
    this.navigationSearch = false;
    const hits = [...this.ensureHits(query)];
    if (!hits.length) {
      this.findIndex = -1;
      this.paintSelection();
      return { index: 0, total: 0, replaced: 0 };
    }
    this.history.do(new ReplaceCommand(this, hits, replacement));
    const status = this.landAfterReplace(query, hits.length);
    this.findIndex = -1;
    return { ...status, index: 0 };
  }

  closeFind(): void {
    this.navigationSearch = false;
    this.invalidateFind();
    this.paintSelection();
  }

  async exportDocx(): Promise<ArrayBuffer> {
    const document = this.body?.document;
    if (!document) {
      throw new Error(t("没有可保存的文档"));
    }
    return this.writer.write(document);
  }

  hitClient(clientX: number, clientY: number): CaretPos | null {
    const world = this.clientToWorld(clientX, clientY);
    const position = this.hit.hit(world.x, world.y, this.hitContext());
    if (!this.bandEdit && (position?.story.slot === "header" || position?.story.slot === "footer")) return null;
    return position;
  }

  pictureAtClient(clientX: number, clientY: number): PictureBox | null {
    const world = this.clientToWorld(clientX, clientY);
    return this.pictureAtWorld(world.x, world.y);
  }

  private pictureAtWorld(x: number, y: number): PictureBox | null {
    return this.hit.pictureAt(x, y, this.hitContext(), 3 / (this.viewport.zoom || 1));
  }

  private clientToWorld(clientX: number, clientY: number): { x: number; y: number } {
    const rect = this.root.getBoundingClientRect();
    const zoom = this.viewport.zoom || 1;
    return { x: (clientX - rect.left + this.root.scrollLeft) / zoom, y: (clientY - rect.top + this.root.scrollTop) / zoom };
  }

  private reflowTable(story: StoryRef, paragraph: Paragraph): void {
    this.relayout.apply(new EditImpact(story, [paragraph]));
    this.paint();
  }

  paint(): void {
    this.cancelScrollPaint();
    this.syncScroll();
    const { draw, viewport, pageSetup } = this;
    draw.clear();
    draw.setFill(WORKSPACE_BG);
    draw.fillRect(0, 0, draw.cssWidth, draw.cssHeight);

    const origins = this.pageOrigins();
    const top = viewport.cssToWorld(0, 0).y;
    const bottom = viewport.cssToWorld(0, draw.cssHeight).y;
    const range = visiblePageRange(pageSetup, this.pageCount, top, bottom);
    this.beginWorldPaint(draw);
    for (let i = range.start; i < range.end; i += 1) {
      this.painter.paint(draw, pageSetup.at(i), origins[i].x, origins[i].y, i, !this.readOnly);
      if (!this.readOnly && this.showPageGrid) this.painter.paintGrid(draw, pageSetup.at(i), origins[i].x, origins[i].y);
    }
    if (!this.bandEdit || this.bandBodyVisible) {
      this.body?.paintOnPages(origins, this.pageLabels, draw, range);
    }
    const editingPage = this.activeBandPage();
    for (let i = range.start; i < range.end; i += 1) {
      const origin = origins[i];
      if (this.bandEdit && this.bandBodyVisible) {
        draw.setFill("rgba(255, 255, 255, 0.55)");
        draw.fillRect(origin.x, origin.y, pageSetup.at(i).width, pageSetup.at(i).height);
      }
      this.paintBands(draw, origin, i);
      if (editingPage === i) this.paintBandGuides(draw, origin, i);
    }
    draw.restore();
    this.paintSelection(origins, range);
    this.commentMargin.paint(this.hitContext(origins), range, viewport.zoom || 1, this.root.clientWidth);
    this.syncNavigation();
    this.notifyStatus("view");
  }

  private paintSelection(origins = this.pageOrigins(), visiblePages?: PageRange): void {
    this.cancelPictureMoveFrame();
    const draw = this.overlay;
    draw.clear();
    this.beginWorldPaint(draw);
    const ctx = this.hitContext(origins);
    const hit = this.navigationSearch ? this.findHits[this.findIndex] : undefined;
    if (!this.bandEdit) this.findPainter.paint(draw, this.navigationSearch ? hit ? [hit] : [] : this.findHits, ctx);
    this.selectionPainter.paint(draw, this.selection, ctx);
    if (!this.readOnly && !this.bandEdit) this.selectionPainter.paintTableHandles(draw, ctx);
    const picture = this.pictureMovePreview ?? this.selectedPicture();
    if (picture && !this.readOnly) {
      this.selectionPainter.paintPictureHandles(draw, picture);
      this.caret.el.hidden = true;
    }
    const preview = this.textBoxDraw.preview;
    if (preview) {
      const zoom = this.viewport.zoom || 1;
      draw.setFill("rgba(76, 136, 200, 0.13)");
      draw.fillRect(preview.x, preview.y, preview.width, preview.height);
      draw.setStroke("#285f9b", 1 / zoom);
      draw.setLineDash([4 / zoom, 3 / zoom]);
      draw.strokeRect(preview.x, preview.y, preview.width, preview.height);
    }
    const tableLine = this.tableDraw.preview;
    if (tableLine) {
      const zoom = this.viewport.zoom || 1;
      draw.setStroke(this.tableDraw.mode === "erase-table" ? "#bd425a" : "#285f9b", 2 / zoom);
      draw.setLineDash([4 / zoom, 3 / zoom]);
      draw.beginPath();
      draw.moveTo(tableLine.from.x, tableLine.from.y);
      draw.lineTo(tableLine.to.x, tableLine.to.y);
      draw.stroke();
    }
    draw.restore();
    if (!this.readOnly && !picture && !this.textBoxDraw.direction) {
      this.caret.sync(this.selection, ctx, this.viewport);
    } else {
      this.caret.el.hidden = true;
    }
    if (!this.ruler.el.hidden) {
      const { zoom, scrollX, scrollY } = this.viewport;
      const { cssWidth, cssHeight } = this.draw;
      const range = visiblePages ?? visiblePageRange(this.pageSetup, this.pageCount, scrollY / zoom, (scrollY + cssHeight) / zoom);
      const paragraph = this.rulerParagraph();
      const index = this.activeBandPage() ?? paragraph?.lines[0]?.pageIndex ?? range.start;
      const setup = this.pageSetup.at(index);
      this.ruler.sync({
        width: cssWidth,
        height: cssHeight,
        zoom,
        pageX: (origins[index]?.x ?? 0) * zoom - scrollX,
        pageTops: origins.slice(range.start, range.end).map((origin) => origin.y * zoom - scrollY),
        pageSetups: origins.slice(range.start, range.end).map((_, i) => this.pageSetup.at(i + range.start)),
        setup, paragraph,
        positions: paragraph && indentMarkers(paragraph, setup.contentWidth),
      });
    }
  }

  private rulerParagraph(): Paragraph | undefined {
    const caret = this.selection.caret();
    const paragraph = caret?.node?.data.paragraph;
    return caret?.story.slot === "body" && !this.pictureFocus && paragraph && !paragraph.isTable && !paragraph.toc
      ? paragraph : undefined;
  }

  private applyRulerIndent(marker: IndentMarker, position: number): void {
    const paragraph = this.rulerParagraph();
    if (!paragraph) return;
    const index = this.activeBandPage() ?? paragraph.lines[0]?.pageIndex ?? this.pageForBandEntry();
    const { contentWidth: width, leftMargin, rightMargin } = this.pageSetup.at(index);
    this.applyFormat({ type: "rulerIndent", marker, position, bounds: { width, leftMargin, rightMargin } });
  }

  private beginWorldPaint(draw: Draw): void {
    const { scrollX, scrollY, zoom } = this.viewport;
    draw.save();
    draw.translate(-scrollX, -scrollY);
    if (zoom !== 1) {
      draw.scale(zoom, zoom);
    }
  }

  documentOf(story: StoryRef): Document | null {
    if (story.slot === "body") {
      return this.body?.document ?? null;
    }
    if (story.slot === "header") {
      return this.headerBands[storySection(story)]?.editor(storyKind(story))?.document ?? null;
    }
    if (story.slot === "footer") {
      return this.footerBands[storySection(story)]?.editor(storyKind(story))?.document ?? null;
    }
    if (story.slot === "textbox") {
      return story.block.drawing?.shape?.text ?? null;
    }
    if (this.body?.document && story.cell.document.numbering.entries().length === 0) {
      story.cell.document.numbering = this.body.document.numbering;
    }
    return story.cell.document;
  }

  flowOwner(pos: CaretPos): { document: Document; story: StoryRef } | null {
    for (const candidate of this.flowCandidates()) {
      if (caretRank(candidate.document, candidate.story, pos) != null) {
        return candidate;
      }
    }
    return null;
  }

  private sameFlow(from: CaretPos, to: CaretPos): boolean {
    const left = this.flowOwner(from);
    const right = this.flowOwner(to);
    return left != null && right != null && left.document === right.document;
  }

  private flowCandidates(): { document: Document; story: StoryRef }[] {
    const candidates: { document: Document; story: StoryRef }[] = [];
    if (this.body?.document) {
      candidates.push({ document: this.body.document, story: { slot: "body" } });
    }
    const kinds: HeaderFooterType[] = ["default", "first", "even"];
    this.headerBands.forEach((bands, sectionIndex) => {
      for (const kind of kinds) {
        const document = bands.editor(kind)?.document;
        if (document) {
          candidates.push({ document, story: { slot: "header", kind, sectionIndex } });
        }
      }
    });
    this.footerBands.forEach((bands, sectionIndex) => {
      for (const kind of kinds) {
        const document = bands.editor(kind)?.document;
        if (document) {
          candidates.push({ document, story: { slot: "footer", kind, sectionIndex } });
        }
      }
    });
    return candidates;
  }

  editorOf(story: StoryRef): StoryEditor | undefined {
    if (story.slot === "body") {
      return this.body;
    }
    if (story.slot === "header") {
      return this.headerBands[storySection(story)]?.editor(storyKind(story));
    }
    if (story.slot === "footer") {
      return this.footerBands[storySection(story)]?.editor(storyKind(story));
    }
    return undefined;
  }

  stories(): { story: StoryRef; document: Document }[] {
    const items: { story: StoryRef; document: Document }[] = [];
    if (this.body?.document) {
      items.push({ story: { slot: "body" }, document: this.body.document });
    }
    for (let index = 0; index < Math.max(this.headerBands.length, this.footerBands.length); index += 1) {
      for (const type of ["default", "first", "even"] as const) {
        const header = this.headerBands[index]?.editor(type)?.document;
        if (header) {
          items.push({ story: { slot: "header", kind: type, sectionIndex: index }, document: header });
        }
        const footer = this.footerBands[index]?.editor(type)?.document;
        if (footer) {
          items.push({ story: { slot: "footer", kind: type, sectionIndex: index }, document: footer });
        }
      }
    }
    return items;
  }

  syncBandExtents(document = this.body?.document): boolean {
    const { pageSetup } = this;
    const beforeTop = pageSetup.contentTop();
    const beforeBottom = pageSetup.contentBottom();
    pageSetup.bandExtent = (index, pageInSection) => {
      const type = HeaderFooterResolver.typeForPage(document?.sections[index], pageInSection, document?.evenAndOddHeaders ?? false);
      return { header: this.headerBands[index]?.extent(type) ?? 0, footer: this.footerBands[index]?.extent(type) ?? 0 };
    };
    const first = pageSetup.bandExtent(0, 1);
    pageSetup.headerFromEdge = this.bandDistance("header", 0, document);
    pageSetup.footerFromEdge = this.bandDistance("footer", 0, document);
    pageSetup.headerExtent = first.header;
    pageSetup.footerExtent = first.footer;
    return pageSetup.pages.length > 0 || beforeTop !== pageSetup.contentTop() || beforeBottom !== pageSetup.contentBottom();
  }

  afterBodyLayout(pageCount: number): void {
    this.refreshPageLabels(pageCount);
    if (pageCount !== this.pageCount) {
      this.setPageCount(pageCount);
    }
  }

  afterEdit(impact: EditImpact): void {
    if (impact.dirty.length || impact.structure !== "none") {
      this.reviewHasRevisions = impact.dirty.some((paragraph) =>
        !!paragraph.node && paragraph.blocks.some((block) => !!block.revision)) ? true : undefined;
    }
    if (this.commentMargin.afterEdit(impact)) this.layout(false);
    if (impact.dirty.length) {
      this.invalidateFind();
      this.navigationPane.contentChanged();
      this.body?.emit(EditorEvents.documentChange, impact);
    }
    // Section and header settings can change without dirtying a body paragraph.
    this.notifyStatus("content");
    this.onSelectionChange(true);
  }

  get hitTester(): HitTester {
    return this.hit;
  }

  hitContext(origins = this.pageOrigins()): HitContext {
    return {
      pageSetup: this.pageSetup,
      origins,
      body: this.body,
      header: this.headerBands[0]?.editor("default"),
      footer: this.footerBands[0]?.editor("default"),
      headers: this.headerBands[0]?.asRecord(),
      footers: this.footerBands[0]?.asRecord(),
      bandType: (slot, pageIndex) => this.bandAt(slot, pageIndex).type,
      bandAt: (slot, pageIndex) => this.bandAt(slot, pageIndex),
      bandEdit: this.bandContext(),
    };
  }

  caretWorld(): CaretBox | null {
    const pos = this.selection.caret();
    return pos ? this.hit.caretBox(pos, this.hitContext()) : null;
  }

  caretCss(): { x: number; y: number; height: number } | null {
    const box = this.caretWorld();
    if (!box) {
      return null;
    }
    const css = this.viewport.worldToCss(box.x, box.y);
    return { x: css.x, y: css.y, height: box.height * (this.viewport.zoom || 1) };
  }

  dispose(): void {
    this.cancelScrollPaint();
    this.navigationPane.dispose();
    this.hostEl.closest(".ho-word-app")?.classList.remove("is-focus-mode");
    this.root.removeEventListener("scroll", this.onScroll);
    this.root.removeEventListener("wheel", this.onWheel);
    window.visualViewport?.removeEventListener("resize", this.onVisualViewport);
    window.visualViewport?.removeEventListener("scroll", this.onVisualViewport);
    document.removeEventListener("keydown", this.onGlobalKeyDown);
    this.textBoxDraw.detach();
    this.tableDraw.detach();
    this.pictureTransform.detach();
    this.input.detach();
    this.tableResize.detach();
    this.pointer.detach();
    this.contextMenu.detach();
    this.caret.remove();
    this.stopImages();
    this.body?.dispose();
    this.body = undefined;
    this.disposeBands();
    this.statusListeners.clear();
    const host = this.hostEl;
    host.replaceChildren();
    host.classList.remove("ho-word-workspace", "is-format-painter");
  }

  private onWheel = (event: WheelEvent): void => {
    if (!event.ctrlKey && !event.metaKey) {
      return;
    }
    event.preventDefault();
    this.setZoom(stepZoom(this.viewport.zoom || 1, event.deltaY < 0 ? 1 : -1));
  };

  private renderPrintImages(): string[] {
    const canvas = document.createElement("canvas");
    const draw = new Draw(canvas);
    const origins = this.pageOrigins();
    const fields = this.snapshotFields();
    const images: string[] = [];
    for (let i = 0; i < origins.length; i += 1) {
      const { width, height } = this.pageSetup.at(i);
      // Printed pixels must not vary with the screen scale or the current zoom.
      draw.resize(width, height, 2 / draw.dpr());
      draw.clear();
      draw.setFill("#ffffff");
      draw.fillRect(0, 0, width, height);
      draw.save();
      draw.translate(-origins[i].x, -origins[i].y);
      this.drawPageSnapshot(draw, origins, i, fields);
      draw.restore();
      images.push(canvas.toDataURL("image/png"));
    }
    return images;
  }

  private paintPagePreviews(previews: PagePreview[]): void {
    const origins = this.pageOrigins();
    const fields = this.snapshotFields();
    for (const { page, canvas } of previews) {
      const index = page - 1;
      const origin = origins[index];
      if (!origin) continue;
      const draw = new Draw(canvas);
      const { width, height } = this.pageSetup.at(index);
      const scale = Math.min(86 / width, 100 / height);
      draw.resize(width * scale, height * scale);
      draw.setFill("#fff");
      draw.fillRect(0, 0, draw.cssWidth, draw.cssHeight);
      draw.save();
      draw.scale(scale);
      draw.translate(-origin.x, -origin.y);
      this.drawPageSnapshot(draw, origins, index, fields);
      draw.restore();
    }
  }

  private snapshotFields(): Map<Block, string> | undefined {
    const body = this.body;
    if (!body?.document) return undefined;
    return buildFieldView(body.document, body.lines, this.pageLabels, this.pageSetup.contentHeight).text;
  }

  private drawPageSnapshot(draw: Draw, origins: ReturnType<Workspace["pageOrigins"]>, page: number, fields?: Map<Block, string>): void {
    const origin = origins[page];
    draw.beginPath();
    draw.rect(origin.x, origin.y, this.pageSetup.at(page).width, this.pageSetup.at(page).height);
    draw.clip();
    this.body?.paintOnPages(origins, this.pageLabels, draw, { start: page, end: page + 1 }, fields);
    this.paintBands(draw, origin, page);
  }

  private paintBands(draw: Draw, origin: { x: number; y: number }, page: number): void {
    if (this.pageSetup.pages[page]?.blank) return;
    const label = this.labelAt(page);
    for (const slot of ["header", "footer"] as const) {
      const band = this.bandAt(slot, page);
      if (!band.editor) continue;
      const pageOrigin = { ...origin, x: origin.x + this.pageSetup.at(page).contentLeft() - band.editor.pageSetup.contentLeft() };
      band.editor.paintOnPages([pageOrigin], [label], draw, undefined, undefined, band.top);
    }
  }

  private paintBandGuides(draw: Draw, origin: { x: number; y: number }, page: number): void {
    const label = this.labelAt(page);
    const active = this.bandEdit?.slot;
    draw.save();
    draw.setFont('12px system-ui, sans-serif');
    for (const slot of ["header", "footer"] as const) {
      const { type } = this.bandAt(slot, page);
      const y = origin.y + (slot === "header" ? this.pageSetup.at(page).contentTop() : this.pageSetup.at(page).contentBottom());
      const prefix = type === "first" ? "首页" : type === "even" ? "偶数页" : "";
      const band = t(prefix + (slot === "header" ? "页眉" : "页脚"));
      const text = t("{label} · 第 {section} 节", { label: band, section: label.sectionIndex + 1 });
      draw.setStroke("#5286b8", 1 / (this.viewport.zoom || 1));
      draw.setLineDash([4, 3]);
      draw.beginPath();
      draw.moveTo(origin.x, y);
      draw.lineTo(origin.x + this.pageSetup.at(page).width, y);
      draw.stroke();
      const top = slot === "header" ? y + 1 : y - 21;
      draw.setFill(active === slot ? "#d6e9fe" : "#edf4fc");
      draw.fillRect(origin.x + 7, top, draw.measureText(text) + 16, 20);
      draw.setFill("#264b72");
      draw.fillText(text, origin.x + 15, top + 14);
    }
    draw.restore();
  }

  private moveFind(query: FindQuery, direction: -1 | 1): FindStatus {
    const hits = this.ensureHits(query);
    if (!hits.length) {
      this.findIndex = -1;
      this.paintSelection();
      return { index: 0, total: 0 };
    }
    const stories = this.searchStories().map((item) => item.story);
    let index = this.findIndex;
    if (index < 0 || index >= hits.length) {
      const caret = this.selection.caret();
      index = direction > 0 ? indexAtOrAfter(hits, caret, stories) : indexBefore(hits, caret, stories);
    } else {
      index = (index + direction + hits.length) % hits.length;
    }
    this.showHit(index);
    return { index: index + 1, total: hits.length };
  }

  private landAfterReplace(query: FindQuery, replaced: number): FindStatus {
    this.findQueryKey = "";
    const hits = this.ensureHits(query);
    if (!hits.length) {
      this.findIndex = -1;
      this.paintSelection();
      return { index: 0, total: 0, replaced };
    }
    const index = indexAtOrAfter(hits, this.selection.caret(), this.searchStories().map((item) => item.story));
    this.showHit(index);
    return { index: index + 1, total: hits.length, replaced };
  }

  private ensureHits(query: FindQuery): FindHit[] {
    const key = `${query.matchCase ? "1" : "0"}\n${query.text}`;
    if (key !== this.findQueryKey) {
      this.findQueryKey = key;
      this.findHits = query.text ? findInStories(this.searchStories(), query, this.trackingRevisions()) : [];
      this.findIndex = -1;
    }
    return this.findHits;
  }

  private showHit(index: number): void {
    const hit = this.findHits[index];
    if (!hit) {
      return;
    }
    this.navigationScroll = undefined;
    this.findIndex = index;
    const start = new CaretPos(hit.story, hit.start, false);
    const end = new CaretPos(hit.story, hit.end, true);
    this.selection.setRange(new SelRange(hit.story, start, end));
    this.onSelectionChange();
  }

  private searchStories() {
    return collectStories(this.stories());
  }

  private invalidateFind(): void {
    this.findHits = [];
    this.findIndex = -1;
    this.findQueryKey = "";
  }

  private cellsInRect(from: TableCell, to: TableCell): TableCell[] {
    return this.hit.cellsInRect(from, to, this.hitContext());
  }

  private followLink(pos: CaretPos): boolean {
    if (this.formatPainterMode !== "off" || this.bandEdit) {
      return false;
    }
    const block = pos.node?.data.block;
    if ((block?.field === "REF" || block?.field === "PAGEREF") && block.fieldInstr) {
      const field = fieldArgs(block.fieldInstr);
      const paragraph = field.switches.has("h") ? this.findBookmark(field.args[0] ?? "") : undefined;
      if (paragraph && this.jumpToParagraph(paragraph)) return true;
    }
    const link = block?.link;
    if (link?.url) {
      if (!/^javascript:/i.test(link.url)) {
        window.open(link.url, "_blank", "noopener,noreferrer");
      }
      return true;
    }
    if (link?.anchor) {
      const paragraph = this.findBookmark(link.anchor);
      if (paragraph && this.jumpToParagraph(paragraph)) {
        return true;
      }
    }
    if (pos.story.slot !== "body") {
      return false;
    }
    const toc = pos.node?.data.paragraph?.toc;
    if (!toc || toc.role !== "entry" || !toc.targetId) {
      return false;
    }
    const document = this.body?.document;
    if (!document) {
      return false;
    }
    let node = document.words.head;
    while (node) {
      if (node.data.paragraph?.id === toc.targetId) {
        this.selection.collapse(new CaretPos({ slot: "body" }, node, false));
        return true;
      }
      node = node.next;
    }
    return false;
  }

  private revealReview(match: (block: Block) => boolean): void {
    for (const { document, story } of this.searchStories()) {
      for (let node = document.words.head; node; node = node.next) {
        if (!node.data.isEnterChar() && node.data.block && match(node.data.block)) {
          this.selection.collapse(new CaretPos(story, node, false));
          this.onSelectionChange();
          return;
        }
      }
    }
  }

  private findBookmark(name: string): Paragraph | undefined {
    const document = this.body?.document;
    if (!document) {
      return undefined;
    }
    let found: Paragraph | undefined;
    const visit = (story: Document): void => {
      story.paragraphs.each((node) => {
        if (!found && node.data.bookmarks.includes(name)) {
          found = node.data;
        }
        const table = node.data.table;
        if (!table || found) {
          return;
        }
        for (const row of table.rows) {
          for (const cell of row.cells) {
            visit(cell.document);
          }
        }
      });
    };
    visit(document);
    return found;
  }

  private jumpToParagraph(paragraph: Paragraph): boolean {
    const document = this.body?.document;
    if (!document) {
      return false;
    }
    let node = document.words.head;
    while (node) {
      if (node.data.paragraph === paragraph) {
        this.selection.collapse(new CaretPos({ slot: "body" }, node, false));
        return true;
      }
      node = node.next;
    }
    let jumped = false;
    const visit = (story: Document, cell?: TableCell): void => {
      if (jumped) {
        return;
      }
      if (cell) {
        let word = story.words.head;
        while (word) {
          if (word.data.paragraph === paragraph) {
            this.selection.collapse(new CaretPos({ slot: "cell", cell }, word, false));
            jumped = true;
            return;
          }
          word = word.next;
        }
      }
      story.paragraphs.each((item) => {
        if (item.data.table) {
          for (const row of item.data.table.rows) {
            for (const nested of row.cells) {
              visit(nested.document, nested);
            }
          }
        }
      });
    };
    visit(document);
    return jumped;
  }

  private placeCaret(): void {
    const head = this.body?.document?.words.head;
    if (head) {
      this.selection.collapse(new CaretPos({ slot: "body" }, head, false));
    }
  }

  onSelectionChange(repaintDocument = false, revealTableLayout = false, focusEditor = true): void {
    if (!this.holdingPicture) {
      const focus = this.pictureFocus;
      const keepTextBox =
        focus?.drawing.shape?.text && !focus.drawing.hidden && this.selection.isEmpty() && this.pictureStillThere(focus);
      this.pictureFocus = this.pictureFromRange() ?? (keepTextBox ? focus : null);
    }
    const selected = this.selection.caret();
    if (this.bandEdit && selected?.story.slot === "body") {
      this.bandEdit = undefined;
      this.bandReturn = undefined;
      repaintDocument = true;
    }
    this.body?.emit(EditorEvents.selectionChange, this.selection);
    const block = this.selection.caret()?.node?.data.block;
    this.commentMargin.select(block?.commentRef ?? block?.commentIds?.at(-1));
    const scrollChanged = this.syncScroll();
    const caretScrolled = this.ensureCaretVisible();
    if (repaintDocument || scrollChanged || caretScrolled || this.scrollFrame !== null) {
      this.paint();
    } else {
      this.paintSelection();
    }
    this.input.sync();
    const active = document.activeElement;
    if (
      focusEditor && (!(active instanceof HTMLElement) ||
      !active.closest(".ho-word-findbar, .ho-word-navigation, .ho-word-rulers, .ho-word-selection-pane, [data-comment-form]"))
    ) {
      this.input.focus();
    }
    this.selectionPane.sync();
    if (selected?.story.slot === "body") this.navigationPane.selectionChanged(selected.node?.data.paragraph ?? undefined);
    for (const handler of this.uiListeners) {
      handler(revealTableLayout);
    }
  }

  private readonly onVisualViewport = (): void => {
    if (document.activeElement?.closest(".ho-word-navigation, .ho-word-rulers, [data-comment-form]") ||
      this.navigationScroll?.top === this.root.scrollTop) return;
    if (this.ensureCaretVisible()) {
      this.paint();
    }
  };

  /** 键盘盖住编辑区时，用视觉视口而不是整块画布高度来判断光标是否还看得见。 */
  private visibleSize(): { width: number; height: number } {
    const width = this.root.clientWidth;
    const height = this.root.clientHeight;
    const viewport = window.visualViewport;
    if (!viewport) {
      return { width, height };
    }
    const rect = this.root.getBoundingClientRect();
    const coveredBottom = Math.max(0, rect.bottom - (viewport.offsetTop + viewport.height));
    const coveredRight = Math.max(0, rect.right - (viewport.offsetLeft + viewport.width));
    return {
      width: Math.max(80, width - coveredRight),
      height: Math.max(80, height - coveredBottom),
    };
  }

  private ensureCaretVisible(): boolean {
    if (this.holdingPicture || this.pictureFocus) {
      return false;
    }
    const box = this.caretCss();
    if (!box) {
      return false;
    }
    const pad = 8;
    const view = this.visibleSize();
    const viewW = view.width;
    const viewH = view.height;
    let dx = 0;
    let dy = 0;
    if (box.y < pad) {
      dy = box.y - pad;
    } else if (box.y + box.height > viewH - pad) {
      dy = box.y + box.height - (viewH - pad);
    }
    if (box.x < pad) {
      dx = box.x - pad;
    } else if (box.x > viewW - pad) {
      dx = box.x - (viewW - pad);
    }
    if (!dx && !dy) {
      return false;
    }
    this.root.scrollLeft += dx;
    this.root.scrollTop += dy;
    return this.syncScroll();
  }

  private applyPageSetup(document: Document): void {
    this.pageSetup.resetA4();
    this.pageSetup.adjustLineHeightInTable = document.adjustLineHeightInTable;
    this.pageSetup.balanceSpaceWidth = document.balanceSpaceWidth;
    this.pageSetup.characterSpacingControl = document.characterSpacingControl;
    this.pageSetup.defaultTabStopTwip = document.defaultTabStopTwip;
    this.pageSetup.decimalSymbol = document.decimalSymbol;
    const section = document.sections[0];
    if (!section) {
      return;
    }
    this.pageSetup.assign(this.pageSetup.forSection(section, document.gutterAtTop));
  }

  pageLayoutState() {
    const doc = this.bodyDocument();
    if (!doc || this.readOnly) return;
    const story = this.selection.caret()?.story;
    let section = this.currentSection();
    if (story?.slot === "cell") {
      let host = this.relayout.findCellHost(story.cell);
      while (host?.parent.slot === "cell") host = this.relayout.findCellHost(host.parent.cell);
      if (host?.parent.slot === "body") section = doc.sections[host.paragraph.sectionIndex];
    } else if (story?.slot === "textbox" && !this.bandEdit) {
      section = doc.sections[this.labelAt(this.pageForBandEntry()).sectionIndex];
    }
    const values = dimensions(section);
    const canBreak = story?.slot === "body" && !!this.selection.primaryRange()?.collapsed() &&
      !this.selection.caret()?.node?.data.paragraph?.isTable &&
      !!columnGeometry(section?.columns, columnSpace(values, doc.gutterAtTop));
    return {
      canSplit: !!this.continuousBoundary(), grid: section?.docGridType ?? "default",
      pitch: section?.linePitchPx, charSpace: section?.gridCharSpace, normalSize: normalSize(doc),
      canBreak, index: section ? doc.sections.indexOf(section) : 0, count: Math.max(1, doc.sections.length),
      columns: section?.columns, values, topGutter: doc.gutterAtTop, rtlGutter: section?.rtlGutter ?? false,
    };
  }

  private continuousBoundary() {
    const caret = this.selection.caret();
    if (this.readOnly || caret?.story.slot !== "body" || !this.selection.primaryRange()?.collapsed()) return;
    const current = caret.node?.data.paragraph;
    const previous = current?.node?.pre?.data;
    if (!current || !previous || previous.isTable || previous.attrs.endsSection || current.isTable) return;
    return previous;
  }

  insertContinuousSection(): void {
    const doc = this.bodyDocument();
    const boundary = this.continuousBoundary();
    if (!doc || !boundary) return;
    const index = boundary.sectionIndex;
    const empty = !doc.sections.length;
    const first = doc.sections[index] ?? new Section();
    const next = Object.assign(new Section(), first, {
      breakType: "continuous" as const, pageNumStart: undefined, titlePg: false,
      headers: new Map(first.headers), footers: new Map(first.footers),
      inheritedHeaders: new Set(first.headers.keys()), inheritedFooters: new Set(first.footers.keys()),
    });
    const before = { endsSection: boundary.attrs.endsSection, sectionBreak: boundary.attrs.sectionBreak };
    this.history.do({
      do: () => {
        if (empty) doc.sections.push(first);
        doc.sections.splice(index + 1, 0, next);
        boundary.attrs.endsSection = true;
        boundary.attrs.sectionBreak = "continuous";
        assignSections(doc);
        this.reflowPageLayout(doc);
      },
      undo: () => {
        doc.sections.splice(index + 1, 1);
        if (empty) doc.sections.pop();
        Object.assign(boundary.attrs, before);
        assignSections(doc);
        this.reflowPageLayout(doc);
      },
    });
    this.notifyUi();
  }

  private reflowPageLayout(doc: Document): void {
    this.applyPageSetup(doc);
    this.disposeBands();
    this.mountBands(doc);
    this.syncBandExtents(doc);
    this.commentMargin.invalidate();
    this.relayout.layoutStory({ slot: "body" });
    this.layout(false);
    this.afterEdit(new EditImpact({ slot: "body" }, []));
  }

  setPageLayout(index: number | "all", patch: PagePatch): number | undefined {
    const doc = this.bodyDocument();
    if (!doc || this.readOnly) return;
    const command = new PageLayoutCommand(doc, index, patch, () => this.reflowPageLayout(doc));
    if (command.applicable) {
      this.history.do(command);
      this.notifyUi();
    }
    return command.invalidSection;
  }

  private currentSection(): Section | undefined {
    const pos = this.selection.caret();
    const index = this.bandEdit?.sectionIndex ?? (
      pos && (pos.story.slot === "header" || pos.story.slot === "footer")
        ? storySection(pos.story)
        : pos?.node?.data.paragraph?.sectionIndex ?? 0);
    return this.body?.document?.sections[index] ?? this.body?.document?.lastSection();
  }

  private mountBands(document: Document): void {
    const cache = new Map<Document, StoryEditor>();
    const resolve = (slot: BandSlot, story: Document, pageSetup: PageSetup) => {
      const shared = { draw: this.draw, viewport: this.viewport, pageSetup };
      const loaded = cache.get(story);
      if (loaded) return loaded;
      const editor = slot === "header" ? new HeaderEditor(shared) : new FooterEditor(shared);
      editor.showMarks = this.showMarks && !this.readOnly;
      editor.attach().load(story).flush();
      cache.set(story, editor);
      return editor;
    };
    const count = Math.max(1, document.sections.length);
    for (let index = 0; index < count; index += 1) {
      const setup = index ? this.pageSetup.forSection(document.sections[index], document.gutterAtTop) : this.pageSetup;
      const headers = new BandEditors((story) => resolve("header", story, setup));
      const footers = new BandEditors((story) => resolve("footer", story, setup));
      headers.load(document.sections[index]?.headers ?? new Map());
      footers.load(document.sections[index]?.footers ?? new Map());
      this.headerBands.push(headers);
      this.footerBands.push(footers);
    }
  }

  private disposeBands(): void {
    for (const bands of [...this.headerBands, ...this.footerBands]) {
      bands.dispose();
    }
    this.headerBands = [];
    this.footerBands = [];
  }

  private refreshPageLabels(count = Math.max(this.pageCount, this.body?.pageCount() ?? 1)): void {
    this.pageLabels = labelPages(
      this.body?.lines ?? [],
      this.pageSetup.contentHeight,
      Math.max(1, count),
      this.body?.document?.sections ?? [],
    );
  }

  private labelAt(pageIndex: number): PageLabel {
    return (
      this.pageLabels[pageIndex] ?? {
        sectionIndex: 0,
        pageInSection: pageIndex + 1,
        pageNumber: pageIndex + 1,
        sectionPages: this.pageCount,
        totalPages: this.pageCount,
      }
    );
  }

  private bandContext() {
    const page = this.activeBandPage();
    return this.bandEdit && page != null ? { slot: this.bandEdit.slot, page } : undefined;
  }

  private bandDistance(slot: BandSlot, sectionIndex: number, document = this.body?.document): number {
    const section = document?.sections[sectionIndex];
    return (slot === "header" ? section?.headerFromEdgePx : section?.footerFromEdgePx) ?? BAND_DEFAULT_DISTANCE;
  }

  private bandAt(slot: BandSlot, pageIndex: number): { type: HeaderFooterType; sectionIndex: number; top: number; editor?: StoryEditor } {
    const label = this.labelAt(pageIndex);
    const section = this.body?.document?.sections[label.sectionIndex] ?? this.body?.document?.lastSection();
    const type = HeaderFooterResolver.typeForPage(
      section,
      label.pageInSection,
      this.body?.document?.evenAndOddHeaders ?? false,
    );
    const bands = slot === "header" ? this.headerBands[label.sectionIndex] : this.footerBands[label.sectionIndex];
    const distance = this.bandDistance(slot, label.sectionIndex);
    const top = slot === "header" ? distance : this.pageSetup.at(pageIndex).height - distance - (bands?.extent(type) ?? 0);
    return { type, sectionIndex: label.sectionIndex, editor: this.pageSetup.pages[pageIndex]?.blank ? undefined : bands?.editor(type), top };
  }

  private pageOrigins() {
    return pageOrigins(this.pageSetup, this.pageCount, this.pageOriginX());
  }

  private layout(repaint = true): void {
    const before = this.viewport.zoom || 1;
    if (this.zoomMode !== "manual") {
      const fit = this.fitZoom();
      if (fit != null) {
        this.viewport.zoom = fit;
      }
    }
    const width = Math.max(1, this.root.clientWidth);
    const height = Math.max(1, this.root.clientHeight);
    const zoom = this.viewport.zoom || 1;
    let cssWidth = this.contentWidth() * zoom;
    if (cssWidth > width && cssWidth - width < 2) {
      cssWidth = width;
    }
    this.sizer.style.width = `${cssWidth}px`;
    this.sizer.style.height = `${this.contentHeight() * zoom}px`;
    this.draw.resize(width, height);
    this.overlay.resize(width, height);
    if (repaint) {
      this.paint();
    }
    if (Math.abs((this.viewport.zoom || 1) - before) > 0.001) {
      for (const handler of this.uiListeners) {
        handler();
      }
    }
  }

  /** 默认适应窄窗口，显式适应页宽或单页时也允许放大。 */
  private fitZoom(): number | null {
    const width = this.root.clientWidth;
    if (width < 64) {
      return null;
    }
    const room = width - 20 - this.commentMargin.gutterWidth(width);
    if (this.zoomMode === "page" || this.zoomMode === "width") {
      const widthFit = room / this.pageSetup.widest;
      const heightFit = (this.root.clientHeight - TOP_PAD * 2) / this.pageSetup.tallest;
      const fit = this.zoomMode === "page" ? Math.min(widthFit, heightFit) : widthFit;
      return Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, fit));
    }
    if (room >= this.pageSetup.widest) {
      return 1;
    }
    return Math.max(MIN_ZOOM, room / this.pageSetup.widest);
  }

  private sidePad(): number {
    const zoom = this.viewport.zoom || 1;
    const width = this.root.clientWidth;
    const world = (width - this.commentMargin.gutterWidth(width)) / zoom;
    if (world >= this.pageSetup.widest + SIDE_PAD * 2) {
      return SIDE_PAD;
    }
    return 8 / zoom;
  }

  private readonly onScroll = (): void => {
    if (!this.syncScroll() || this.scrollFrame !== null) {
      return;
    }
    this.scrollFrame = window.requestAnimationFrame(() => {
      this.scrollFrame = null;
      this.paint();
    });
  };

  private cancelScrollPaint(): void {
    if (this.scrollFrame !== null) {
      window.cancelAnimationFrame(this.scrollFrame);
      this.scrollFrame = null;
    }
  }

  private syncScroll(): boolean {
    const { scrollLeft, scrollTop } = this.root;
    const changed = this.viewport.scrollX !== scrollLeft || this.viewport.scrollY !== scrollTop;
    this.viewport.scrollX = scrollLeft;
    this.viewport.scrollY = scrollTop;
    return changed;
  }

  private pageOriginX(): number {
    const zoom = this.viewport.zoom || 1;
    const width = this.root.clientWidth;
    const remaining = width - this.commentMargin.gutterWidth(width);
    return pageOriginX(remaining / zoom, this.pageSetup.widest, this.sidePad());
  }

  private contentWidth(): number {
    const gutter = this.commentMargin.gutterWidth(this.root.clientWidth) / (this.viewport.zoom || 1);
    return this.pageOriginX() + this.pageSetup.widest + gutter + this.sidePad();
  }

  private contentHeight(): number {
    return TOP_PAD + this.pageSetup.stackHeight(this.pageCount) + TOP_PAD;
  }
}

function listLevelOf(paragraph: { isTable?: boolean; attrs: { numId?: string; ilvl?: string } } | null | undefined): number | undefined {
  if (!paragraph || paragraph.isTable || !paragraph.attrs.numId || paragraph.attrs.numId === "0") {
    return undefined;
  }
  const level = Number(paragraph.attrs.ilvl ?? "0");
  return Number.isFinite(level) ? level : 0;
}

function tableHasDirectCell(table: Table, target: TableCell): boolean {
  return table.rows.some((row) => row.cells.includes(target));
}

function tableHasDirectCells(table: Table, cells: TableCell[]): boolean {
  if (cells.length <= 1) return true;
  const direct = new Set(cellsInReadingOrder(table));
  return cells.every((cell) => direct.has(cell));
}

function tableContainsTable(outer: Table, target: Table): boolean {
  for (const row of outer.rows) {
    for (const cell of row.cells) {
      let node = cell.document.words.head;
      while (node) {
        const nested = node.data.kind === "table" ? node.data.table : undefined;
        if (nested === target || (nested && tableContainsTable(nested, target))) {
          return true;
        }
        node = node.next;
      }
    }
  }
  return false;
}
