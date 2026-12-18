import { t } from "../locale";
import type { PictureWrap } from "../../edit/PictureTransform";
import { RibbonIcons } from "../ribbon/RibbonIcons";
import { MenuIcons } from "./ContextMenuIcons";
import type {
  ContextMenuAction,
  ContextMenuEntry,
  ContextMenuKind,
  ContextMenuState,
  TableMenuState,
  TextMenuState,
} from "./ContextMenuItem";

const WRAPS: Array<{ wrap: PictureWrap; label: string }> = [
  { wrap: "inline", label: "嵌入型" },
  { wrap: "square", label: "四周型" },
  { wrap: "tight", label: "紧密型" },
  { wrap: "through", label: "穿越型" },
  { wrap: "topBottom", label: "上下型" },
  { wrap: "behind", label: "衬于文字下方" },
  { wrap: "front", label: "浮于文字上方" },
];

interface ItemExtra {
  checked?: boolean;
  icon?: string;
  glyph?: string;
  glyphClass?: string;
  shortcut?: string;
}

function item(action: ContextMenuAction, label: string, enabled: boolean, extra: ItemExtra = {}): ContextMenuEntry {
  return { kind: "item", action, label, enabled, ...extra };
}

function clipboard(canEdit: boolean, includeDelete: boolean): ContextMenuEntry[] {
  const entries: ContextMenuEntry[] = [
    item("cut", t("剪切"), canEdit, { icon: RibbonIcons.cut, shortcut: "Ctrl+X" }),
    item("copy", t("复制"), canEdit, { icon: RibbonIcons.copy, shortcut: "Ctrl+C" }),
    item("paste", t("粘贴"), true, { icon: RibbonIcons.paste, shortcut: "Ctrl+V" }),
  ];
  if (includeDelete) {
    entries.push(item("delete", t("删除"), canEdit, { icon: MenuIcons.trash, shortcut: "Del" }));
  }
  return entries;
}

function alignOn(align: string, value: string): boolean {
  if (value === "left") {
    return align === "left" || align === "start" || align === "";
  }
  if (value === "right") {
    return align === "right" || align === "end";
  }
  if (value === "both") {
    return align === "both" || align === "justify";
  }
  return align === value;
}

export class ContextMenuBuilder {
  build(kind: ContextMenuKind, state: ContextMenuState | boolean): ContextMenuEntry[] {
    const options: ContextMenuState = typeof state === "boolean" ? { canEdit: state } : state;
    if (options.readOnly) {
      return [
        item("copy", t("复制"), options.canEdit, { icon: RibbonIcons.copy, shortcut: "Ctrl+C" }),
        item("find", t("查找"), true, { icon: RibbonIcons.find, shortcut: "Ctrl+F" }),
      ];
    }
    if (kind === "picture") {
      return [
        ...clipboard(options.canEdit, false),
        item("delete", t("删除"), true, { icon: MenuIcons.trash, shortcut: "Del" }),
        { kind: "separator" },
        this.wrapMenu(options.pictureWrap ?? null),
      ];
    }
    if (kind === "table") {
      return [...clipboard(options.canEdit, false), { kind: "separator" }, ...this.tableMenus(options.table)];
    }
    return [...clipboard(options.canEdit, true), { kind: "separator" }, ...this.textMenus(options.text)];
  }

  private textMenus(text: TextMenuState | undefined): ContextMenuEntry[] {
    const state: TextMenuState = text ?? {
      bold: false,
      italic: false,
      underline: false,
      strike: false,
      superscript: false,
      subscript: false,
      align: "left",
      lineSpacing: "1",
      style: "normal",
      canIndentLess: true,
      hasLink: false,
      hasList: false,
    };
    return [
      this.fontMenu(state),
      this.paragraphMenu(state),
      this.listMenu(state),
      { kind: "separator" },
      item("link", t("超链接"), true, { icon: RibbonIcons.link }),
      item("clearLink", t("取消超链接"), state.hasLink, { icon: RibbonIcons.link }),
      { kind: "separator" },
      item("find", t("查找"), true, { icon: RibbonIcons.find, shortcut: "Ctrl+F" }),
      item("replace", t("替换"), true, { icon: RibbonIcons.replace, shortcut: "Ctrl+H" }),
      item("comment", t("新建批注"), true, { icon: RibbonIcons.comment }),
    ];
  }

  private fontMenu(state: TextMenuState): ContextMenuEntry {
    return {
      kind: "submenu",
      label: t("字体"),
      enabled: true,
      icon: MenuIcons.font,
      children: [
        item("bold", t("加粗"), true, { glyph: "B", glyphClass: "is-bold", shortcut: "Ctrl+B", checked: state.bold }),
        item("italic", t("倾斜"), true, { glyph: "I", glyphClass: "is-italic", shortcut: "Ctrl+I", checked: state.italic }),
        item("underline", t("下划线"), true, { glyph: "U", glyphClass: "is-underline", shortcut: "Ctrl+U", checked: state.underline }),
        item("strike", t("删除线"), true, { glyph: "S", glyphClass: "is-strike", checked: state.strike }),
        item("superscript", t("上标"), true, { glyph: "x²", checked: state.superscript }),
        item("subscript", t("下标"), true, { glyph: "x₂", checked: state.subscript }),
        { kind: "separator" },
        item("clearFormat", t("清除格式"), true, { glyph: "Aa" }),
      ],
    };
  }

  private paragraphMenu(state: TextMenuState): ContextMenuEntry {
    return {
      kind: "submenu",
      label: t("段落"),
      enabled: true,
      icon: RibbonIcons.alignLeft,
      children: [
        item("alignLeft", t("左对齐"), true, { icon: RibbonIcons.alignLeft, checked: alignOn(state.align, "left") }),
        item("alignCenter", t("居中"), true, { icon: RibbonIcons.alignCenter, checked: alignOn(state.align, "center") }),
        item("alignRight", t("右对齐"), true, { icon: RibbonIcons.alignRight, checked: alignOn(state.align, "right") }),
        item("alignBoth", t("两端对齐"), true, { icon: RibbonIcons.alignBoth, checked: alignOn(state.align, "both") }),
        { kind: "separator" },
        item("indentMore", t("增加缩进"), true, { icon: RibbonIcons.indentMore }),
        item("indentLess", t("减少缩进"), state.canIndentLess, { icon: RibbonIcons.indentLess }),
        { kind: "separator" },
        item("spacing1", t("单倍行距"), true, { checked: state.lineSpacing === "1" }),
        item("spacing115", t("1.15 倍行距"), true, { checked: state.lineSpacing === "1.15" }),
        item("spacing15", t("1.5 倍行距"), true, { checked: state.lineSpacing === "1.5" }),
        item("spacing2", t("2 倍行距"), true, { checked: state.lineSpacing === "2" }),
        { kind: "separator" },
        item("styleNormal", t("正文"), true, { checked: state.style === "normal" }),
        item("styleHeading1", t("标题 1"), true, { checked: state.style === "heading1" }),
        item("styleHeading2", t("标题 2"), true, { checked: state.style === "heading2" }),
        item("styleHeading3", t("标题 3"), true, { checked: state.style === "heading3" }),
      ],
    };
  }

  private listMenu(state: TextMenuState): ContextMenuEntry {
    return {
      kind: "submenu",
      label: t("编号"),
      enabled: true,
      icon: RibbonIcons.list,
      children: [
        item("bulletToggle", t("项目符号"), true, { icon: RibbonIcons.bullet }),
        item("numberingToggle", t("编号列表"), true, { icon: RibbonIcons.numbering }),
        item("outlineApply", t("套用大纲"), true),
        item("outlinePromote", t("提升一级"), state.hasList),
        item("outlineDemote", t("降低一级"), state.hasList),
        item("outlineClear", t("取消编号"), state.hasList),
      ],
    };
  }

  private tableMenus(table: TableMenuState | undefined): ContextMenuEntry[] {
    const state = table ?? { canMerge: false, canSplit: false, canDeleteRow: true, canDeleteCol: true };
    return [
      {
        kind: "submenu",
        label: t("插入"),
        enabled: true,
        icon: RibbonIcons.table,
        children: [
          item("insertRowAbove", t("在上方插入行"), true, { icon: MenuIcons.row }),
          item("insertRowBelow", t("在下方插入行"), true, { icon: MenuIcons.row }),
          item("insertColLeft", t("在左侧插入列"), true, { icon: MenuIcons.col }),
          item("insertColRight", t("在右侧插入列"), true, { icon: MenuIcons.col }),
        ],
      },
      {
        kind: "submenu",
        label: t("删除"),
        enabled: true,
        icon: MenuIcons.trash,
        children: [
          item("deleteRow", t("删除行"), state.canDeleteRow, { icon: MenuIcons.row }),
          item("deleteCol", t("删除列"), state.canDeleteCol, { icon: MenuIcons.col }),
          item("deleteTable", t("删除表格"), true, { icon: MenuIcons.trash }),
        ],
      },
      { kind: "separator" },
      item("mergeCells", t("合并单元格"), state.canMerge, { icon: MenuIcons.merge }),
      item("splitCell", t("拆分单元格"), state.canSplit, { icon: MenuIcons.split }),
    ];
  }

  private wrapMenu(current: PictureWrap | null): ContextMenuEntry {
    return {
      kind: "submenu",
      label: t("环绕文字"),
      enabled: true,
      icon: RibbonIcons.wrap,
      children: WRAPS.map((entry) => item(`wrap:${entry.wrap}`, t(entry.label), true, { checked: entry.wrap === current })),
    };
  }
}
