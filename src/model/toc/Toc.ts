import { Block } from "../block/Block";
import { Paragraph } from "../block/Paragraph";
import type { Document } from "../document/Document";
import { formatPageNumber, labelPages } from "../document/PageLabel";
import { fieldArgs } from "../field/TextLink";
import type { Line } from "../line/Line";
import type { RunStyle } from "../style/RunStyle";
import type { TabStop } from "../style/ParagraphAttrs";
import type { StyleSheet } from "../style/StyleSheet";

/** 目录段落：标题、条目或域结束标记。 */
export interface TocMark {
  role: "start" | "entry" | "end";
  maxLevel: number;
  level: number;
  targetId: number;
  targetBookmark: string;
  page: number;
  startsField?: boolean;
  pageText?: string;
  /** Original DOC field result, independent of browser pagination until an explicit TOC update. */
  docPageText?: string;
  pageStyle?: RunStyle;
  omitPage?: boolean;
  preserveCachedPage?: boolean;
}

/** 读入时从域指令和超链接上摘下来的信息，绑定后再用。 */
export interface TocHint {
  instruction: string;
  fieldEnd: boolean;
  endsToc?: boolean;
  anchor?: string;
}

export interface TocHeading {
  paragraph: Paragraph;
  level: number;
  text: string;
}


export function headingLevelFromName(name: string | undefined): number | undefined {
  if (!name) {
    return undefined;
  }
  const match = name.trim().match(/^(?:heading|标题)\s*([1-9])$/i);
  return match ? Number(match[1]) : undefined;
}

export function tocStyleLevel(styleId?: string, name?: string): number | undefined {
  const match = `${styleId ?? ""} ${name ?? ""}`.match(/(?:\btoc|目录)\s*([1-9])\b/i);
  return match ? Number(match[1]) : undefined;
}

export function isTocStart(paragraph: Paragraph): boolean {
  const toc = paragraph.toc;
  return toc?.role === "start" || toc?.startsField === true;
}

export function tocPageLabel(toc: TocMark): string {
  return toc.pageText ?? (toc.page > 0 ? String(toc.page) : "");
}

export function exportedTocPageLabel(toc: TocMark): string {
  return toc.docPageText ?? tocPageLabel(toc);
}

export function tocPageTab(paragraph: Paragraph): TabStop | undefined {
  let right: TabStop | undefined;
  for (const stop of paragraph.attrs.tabs ?? []) {
    if (stop.val === "right" || stop.val === "decimal") right = stop;
  }
  return right;
}

export function tocPageRight(paragraph: Paragraph, contentWidth: number): number {
  return Math.max(0, Math.min(tocPageTab(paragraph)?.posPx ?? contentWidth, contentWidth - 2));
}

export function tocInstructionLevel(instr: string): number | null {
  const trimmed = instr.trim();
  if (!/^TOC\b/i.test(trimmed)) {
    return null;
  }
  const range = trimmed.match(/\\o\s*"(\d+)\s*-\s*(\d+)"/i);
  if (!range) {
    return 3;
  }
  const max = Number(range[2]);
  return max >= 1 && max <= 9 ? max : 3;
}

export function outlineLevelOf(paragraph: Paragraph, styles: StyleSheet): number | undefined {
  if (paragraph.isTable || paragraph.toc) {
    return undefined;
  }
  const level = paragraph.attrs.outlineLevel;
  if (level === 10) return undefined;
  if (level != null && level >= 1 && level <= 9) {
    return level;
  }
  const styleId = paragraph.attrs.styleId;
  if (!styleId) {
    return undefined;
  }
  return headingLevelFromName(styles.get(styleId)?.name) ?? headingLevelFromName(styleId);
}

export function headingText(paragraph: Paragraph): string {
  const label = paragraph.attrs.titleSerial?.label ?? "";
  return `${label}${paragraph.getFullText()}`.replace(/\s+/g, " ").trim();
}

export function collectHeadings(document: Document, maxLevel: number): TocHeading[] {
  const found: TocHeading[] = [];
  document.paragraphs.each((node) => {
    const paragraph = node.data;
    const level = outlineLevelOf(paragraph, document.styles);
    if (!level || level > maxLevel) {
      return;
    }
    if (!paragraph.getFullText().trim()) return;
    const text = headingText(paragraph);
    found.push({ paragraph, level, text });
  });
  return found;
}

/** 没有目录时插在 anchor 前面；已有目录则按当前标题重做条目。 */
export function syncToc(document: Document, insertBefore: Paragraph | null, title = "目录"): void {
  ensureTocStyles(document);
  let starts = document.paragraphs.toArray().filter(isTocStart);
  if (!starts.length) {
    const start = makeStart(document, 3, title);
    if (insertBefore) {
      document.insertParagraphBefore(insertBefore, start);
    } else {
      document.addParagraph(start);
    }
    starts = [start];
  }
  for (const start of starts) {
    rebuildAround(document, start);
  }
}

export function assignTocPages(document: Document, pageHeight: number, lines?: Line[]): void {
  if (!Number.isFinite(pageHeight) || pageHeight <= 0) {
    return;
  }
  const entries: TocMark[] = [];
  document.paragraphs.each((node) => {
    const toc = node.data.toc;
    if (toc?.role === "entry" && !toc.omitPage && !toc.preserveCachedPage) entries.push(toc);
  });
  if (!entries.length) return;

  const pageOf = (line: Line): number => Math.max(0, line.pageIndex ?? Math.floor(line.top / pageHeight));
  const bodyLines = lines ?? document.paragraphs.toArray().flatMap((paragraph) => paragraph.lines);
  const count = bodyLines.reduce((max, line) => Math.max(max, pageOf(line) + 1), 1);
  const labels = labelPages(bodyLines, pageHeight, count, document.sections);
  const targets = new Map<number, Paragraph>(document.paragraphs.toArray().map((paragraph) => [paragraph.id, paragraph]));
  for (const toc of entries) {
    const first = targets.get(toc.targetId)?.lines.find((line) => line.type !== "page");
    if (!first) continue;
    const label = labels[pageOf(first)];
    if (!label) continue;
    toc.page = label.pageNumber;
    toc.pageText = formatPageNumber(label.pageNumber, label.fmt);
  }
}

/** 把读入的 TOC 域结果绑成可刷新的目录条目。 */
export function bindDocumentToc(document: Document, options: { keepDocPageText?: boolean } = {}): void {
  const bookmarks = new Map<string, Paragraph>();
  document.paragraphs.each((node) => {
    for (const name of node.data.bookmarks) {
      bookmarks.set(name, node.data);
    }
  });

  let active: number | null = null;
  let entries: TocMark[] = [];
  const complete = () => {
    // Updating a partially linked TOC would mix the document's saved pages with this layout's pages.
    if (entries.some((entry) => !entry.omitPage && !entry.targetId)) {
      for (const entry of entries) entry.preserveCachedPage = true;
    }
    entries = [];
    active = null;
  };
  document.paragraphs.each((node) => {
    const paragraph = node.data;
    const hint = paragraph.tocHint;
    const maxLevel = hint ? tocInstructionLevel(hint.instruction) : null;
    const styleName = paragraph.attrs.styleId ? document.styles.get(paragraph.attrs.styleId)?.name : undefined;
    const level = tocStyleLevel(paragraph.attrs.styleId, styleName);
    const isEntry = !!level || !!hint?.anchor || paragraph.blocks.some((block) => block.field === "PAGEREF");
    if (maxLevel != null) {
      complete();
      active = maxLevel;
      if (!isEntry) {
        paragraph.toc = mark("start", maxLevel, 0, 0, "");
        if (hint?.endsToc) complete();
        return;
      }
    }
    if (active == null) {
      return;
    }
    if (isTocEnd(paragraph, hint)) {
      paragraph.toc = mark("end", active, 0, 0, "");
      complete();
      return;
    }
    if (!isEntry) {
      complete();
      return;
    }
    const result = splitEntry(paragraph);
    const anchor = hint?.anchor ?? result.bookmark;
    const target = anchor ? bookmarks.get(anchor) : undefined;
    paragraph.toc = {
      ...mark("entry", active, level ?? 1, target?.id ?? 0, anchor),
      startsField: maxLevel != null,
      pageText: result.pageText,
      docPageText: options.keepDocPageText && result.pageText ? result.pageText : undefined,
      pageStyle: result.pageStyle,
      omitPage: !result.hasPage,
    };
    entries.push(paragraph.toc);
    if (hint?.endsToc) complete();
  });
  complete();
}

function rebuildAround(document: Document, start: Paragraph): void {
  const maxLevel = start.toc?.maxLevel || 3;
  const headings = collectHeadings(document, maxLevel);
  const startsOnEntry = start.toc?.role === "entry";
  if (startsOnEntry && !headings.length) return;
  const formats = new Map<number, Paragraph>();
  if (startsOnEntry) formats.set(start.toc!.level, start);
  let previousEnd = startsOnEntry && start.attrs.endsSection ? start : undefined;
  let node = start.node?.next ?? null;
  while (node) {
    const role = node.data.toc?.role;
    if (isTocStart(node.data) || (role !== "entry" && role !== "end")) {
      break;
    }
    if (role === "entry" && !formats.has(node.data.toc!.level)) formats.set(node.data.toc!.level, node.data);
    if (node.data.attrs.endsSection) previousEnd = node.data;
    const next = node.next;
    document.removeParagraph(node.data);
    node = next;
    if (role === "end") break;
  }
  let after = start;
  for (const heading of headings) {
    const bookmark = ensureBookmark(heading.paragraph);
    const entry = makeEntry(document, heading, maxLevel, bookmark);
    const format = formats.get(heading.level);
    if (format) {
      entry.attrs = { ...format.attrs };
      delete entry.attrs.endsSection;
      entry.blocks[0].style = { ...format.blocks[0]?.style };
      entry.toc!.omitPage = format.toc?.omitPage;
      entry.toc!.pageStyle = format.toc?.pageStyle;
    }
    entry.sectionIndex = start.sectionIndex;
    if (startsOnEntry && after === start) entry.toc!.startsField = true;
    document.insertParagraphAfter(after, entry);
    after = entry;
  }
  const end = makeEnd(document, maxLevel);
  end.sectionIndex = start.sectionIndex;
  if (previousEnd?.attrs.endsSection) {
    end.attrs.endsSection = true;
    end.sectionBreak = previousEnd.sectionBreak;
  }
  document.insertParagraphAfter(after, end);
  if (startsOnEntry) document.removeParagraph(start);
}

function makeStart(document: Document, maxLevel: number, title: string): Paragraph {
  const paragraph = new Paragraph(document.nextParagraphId());
  const block = new Block();
  block.text = title;
  block.style = { bold: true, color: "#1F4E79", fontSizePx: 22, fontFamily: "黑体", wEastAsia: "黑体", wAscii: "黑体" };
  paragraph.addBlock(block);
  paragraph.attrs = { textAlign: "center", snapToGrid: "0", widowControl: "0" };
  paragraph.toc = mark("start", maxLevel, 0, 0, "");
  return paragraph;
}

function makeEntry(document: Document, heading: TocHeading, maxLevel: number, bookmark: string): Paragraph {
  const paragraph = new Paragraph(document.nextParagraphId());
  const block = new Block();
  block.text = heading.text;
  block.style = { color: "#0563C1" };
  paragraph.addBlock(block);
  applyEntryAttrs(paragraph, heading.level);
  paragraph.toc = mark("entry", maxLevel, heading.level, heading.paragraph.id, bookmark);
  return paragraph;
}

function makeEnd(document: Document, maxLevel: number): Paragraph {
  const paragraph = new Paragraph(document.nextParagraphId());
  paragraph.addBlock(new Block());
  paragraph.attrs = { snapToGrid: "0", widowControl: "0" };
  paragraph.toc = mark("end", maxLevel, 0, 0, "");
  return paragraph;
}

function mark(role: TocMark["role"], maxLevel: number, level: number, targetId: number, targetBookmark: string): TocMark {
  return { role, maxLevel, level, targetId, targetBookmark, page: 0 };
}

function ensureBookmark(paragraph: Paragraph): string {
  const existing = paragraph.bookmarks.find((name) => name.startsWith("_Toc"));
  if (existing) {
    return existing;
  }
  const name = `_Toc${paragraph.id}`;
  paragraph.bookmarks.push(name);
  return name;
}

function ensureTocStyles(document: Document): void {
  for (let level = 1; level <= 9; level += 1) {
    const styleId = `TOC${level}`;
    if (document.styles.get(styleId)) {
      continue;
    }
    document.styles.add({ styleId, name: `toc ${level}`, type: "paragraph" });
  }
}

function applyEntryAttrs(paragraph: Paragraph, level: number): void {
  paragraph.attrs.leftChars = (level - 1) * 200;
  paragraph.attrs.rightChars = 500;
  paragraph.attrs.snapToGrid = "0";
  paragraph.attrs.widowControl = "0";
  if (!paragraph.attrs.styleId) {
    paragraph.attrs.styleId = `TOC${level}`;
  }
}

function isTocEnd(paragraph: Paragraph, hint: TocHint | undefined): boolean {
  if (!hint?.fieldEnd || hint.anchor) {
    return false;
  }
  if (hasInstruction(hint.instruction, "TOC") || hasInstruction(hint.instruction, "PAGEREF")) {
    return false;
  }
  return paragraph.getFullText().trim() === "";
}

function hasInstruction(instruction: string, name: string): boolean {
  return instruction.split(/\s+/).some((token) => token.toUpperCase() === name);
}

function splitEntry(paragraph: Paragraph) {
  const blocks = paragraph.blocks;
  const fieldAt = blocks.findIndex((block) => block.field === "PAGEREF");
  let tabAt = (fieldAt >= 0 ? fieldAt : blocks.length) - 1;
  while (tabAt >= 0 && blocks[tabAt].text !== "\t") tabAt -= 1;
  const start = fieldAt >= 0 ? fieldAt : tabAt + 1;
  if (fieldAt < 0 && tabAt < 0) return { hasPage: false, bookmark: "" };
  paragraph.blocks = blocks.slice(0, tabAt >= 0 ? tabAt : fieldAt);
  if (!paragraph.blocks.length) paragraph.addBlock(new Block());
  const result = blocks.slice(start);
  return {
    hasPage: true,
    bookmark: fieldAt >= 0 ? fieldArgs(blocks[fieldAt].fieldInstr ?? "").args[0] ?? "" : "",
    pageText: result.map((block) => block.text).join("").trim(),
    pageStyle: result.find((block) => block.text)?.style,
  };
}
