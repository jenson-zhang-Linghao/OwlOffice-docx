import { flagOn } from "../../model/style/ParagraphAttrs";
import { characterPitch, normalSize, sectionGridPitch } from "../line/FontGrid";
import { LineMetrics } from "../line/LineMetrics";
import { Document } from "../../model/document/Document";
import type { Section } from "../../model/document/Section";
import type { Line } from "../../model/line/Line";
import type { LayoutConstraints } from "../LayoutConstraints";
import { PageSetup } from "../../render/page/PageSetup";
import { balanceLastPage, columnCount, columnGeometry } from "./Columns";
import { PageFlow, needsBlankPage } from "./PageFlow";

export function usesPageLayout(doc: Document, c: LayoutConstraints): boolean {
  return doc.sections.length > 0 && !!c.pageSetup && c.paginate !== false && doc.kind === "body" &&
    (doc.sections.length > 1 || columnCount(doc.sections[0]?.columns) > 1 || doc.mirrorMargins || doc.evenAndOddHeaders || !!doc.sections[0]?.titlePg || !!sectionGridPitch(doc.sections[0]) || !!characterPitch(doc.sections[0], 1));
}

function sameColumns(a: Section, b: Section): boolean {
  const x = a.columns, y = b.columns;
  const count = columnCount(x);
  if (count !== columnCount(y)) return false;
  if (count === 1) return true;
  if (x?.spacingPx !== y?.spacingPx || x?.separator !== y?.separator ||
      (x?.equalWidth === false) !== (y?.equalWidth === false)) return false;
  return x?.equalWidth !== false || (x.items.length === y?.items.length && x.items.every((item, i) =>
    item.widthPx === y.items[i].widthPx && item.spacingPx === y.items[i].spacingPx));
}

function samePaper(a: Section, b: Section): boolean {
  return a.pageWidthPx === b.pageWidthPx && a.pageHeightPx === b.pageHeightPx;
}

/** 每个独立排版的节在本地坐标中分页。段落和字节点仍来自原文，保留选区和撤销引用。 */
export function layoutSections(
  doc: Document, constraints: LayoutConstraints, root: PageSetup,
  layout: (view: Document, c: LayoutConstraints, widths?: readonly number[]) => Line[],
): Line[] {
  root.pages = [];
  doc.anchors = [];
  const result: Line[] = [];
  let paragraph = doc.paragraphs.head;
  let word = doc.words.head;
  const baseSize = normalSize(doc);
  let used = 0;
  let prior: Section | undefined;
  while (paragraph) {
    const index = paragraph.data.sectionIndex;
    const section = doc.sections[index];
    if (root.pages.length && needsBlankPage(section.breakType, root.pages.length)) {
      const previous = root.pages.at(-1)!.setup;
      const blank = new PageSetup(previous);
      if (doc.mirrorMargins) [blank.leftMargin, blank.rightMargin] = [blank.rightMargin, blank.leftMargin];
      root.addPage(blank, true);
    }
    const previous = root.pages.at(-1)?.setup;
    const candidate = root.forSection(section, doc.gutterAtTop);
    const metrics = new LineMetrics();
    metrics.gridPitchPx = sectionGridPitch(section);
    const firstHeight = word && section.breakType === "continuous"
      ? metrics.estimateWordHeight(word.data, metrics.beforeHeight(paragraph.data, true)) : 1;
    const shared = !!previous && !!prior && section.breakType === "continuous" &&
      samePaper(prior, section) && Math.abs(previous.contentWidth - candidate.contentWidth) < .01 &&
      used > 0 && used + Math.max(1, firstHeight) <= previous.contentHeight &&
      !flagOn(paragraph.data.attrs.pageBreakBefore) && word?.data.kind !== "page";
    const startY = shared ? used : 0;
    const base = root.pages.length - Number(shared);
    prior = section;
    const setups: PageSetup[] = shared ? [previous!] : [];
    const pageAt = (local: number) => {
      if (setups[local]) return setups[local];
      const page = root.forSection(section, doc.gutterAtTop);
      const extent = root.bandExtent?.(index, local + 1);
      page.headerExtent = extent?.header ?? 0;
      page.footerExtent = extent?.footer ?? 0;
      if (doc.mirrorMargins && (base + local) % 2) {
        [page.leftMargin, page.rightMargin] = [page.rightMargin, page.leftMargin];
      }
      return setups[local] = page;
    };
    const setup = pageAt(0);
    const columns = columnGeometry(section.columns, setup.contentWidth);
    const n = columns?.count ?? 1;
    const paper = (slot: number) => Math.floor(slot / n);
    const columnX = (slot: number) => columns?.offsets[slot % n] ?? 0;
    const view = new Document();
    view.fitDocxCellPunctuation = doc.fitDocxCellPunctuation;
    const start = word;
    let last = index;
    while (paragraph) {
      const p = paragraph.data;
      if (p.sectionIndex !== last) {
        const next = doc.sections[p.sectionIndex];
        if (next.breakType !== "continuous" || !samePaper(section, next) || !sameColumns(section, next) ||
          next.docGridType !== section.docGridType || next.linePitchPx !== section.linePitchPx ||
          next.gridCharSpace !== section.gridCharSpace) break;
        last = p.sectionIndex;
      }
      view.paragraphs.append(p);
      while (word && word.data.paragraph === p) word = word.next;
      paragraph = paragraph.next;
    }
    const room = (slot: number) => pageAt(paper(slot)).contentHeight - (slot < n ? startY : 0);
    const pages = new PageFlow(Math.max(1, room(0)), room, n);
    const localConstraints: LayoutConstraints = {
      ...constraints, pageSetup: undefined, pages, pageAt: i => pageAt(paper(i)), pageBase: base, wordRange: { start, end: word },
      contentWidth: columns ? Math.min(...columns.widths) : setup.contentWidth, contentHeight: pages.height, pageWidth: setup.width, pageHeight: setup.height,
      leftMargin: setup.leftMargin, topMargin: setup.contentTop(), storyTop: setup.contentTop(),
      linePitchPx: setup.linePitchPx,
    };
    const run = (widths?: number[]) => {
      const lines = layout(view, localConstraints, widths);
      if (columns && !view.anchors.length) balanceLastPage(lines, pages);
      return lines;
    };
    let lines: Line[];
    if (columns && columns.widths.some(w => w !== localConstraints.contentWidth)) {
      // A width change can move later lines into another column. Preserve the measured
      // advances because justification and punctuation fitting mutate them in place.
      const metrics = [];
      for (let node = start; node && node !== word; node = node.next) {
        const { kernedWidth, spacingAfter, inkOffsetX } = node.data;
        metrics.push({ target: node.data, kernedWidth, spacingAfter, inkOffsetX });
      }
      lines = run();
      const wrapped = view.anchors.some(anchor => anchor.wrap !== "none") || lines.some(l => l.paragraph?.hasAnchor && l.type === "table");
      for (let pass = 0; pass < 10 && !wrapped; pass++) {
        const widths = lines.map(line => {
          const width = columns.widths[pages.index(line.top) % n];
          // When the last sheet alternates between two break points, keep the narrower fit.
          return pass < 5 ? width : Math.min(width, line.contentWidth);
        });
        if (lines.every((line, i) => line.contentWidth === widths[i])) break;
        for (const { target, kernedWidth, spacingAfter, inkOffsetX } of metrics) {
          target.kernedWidth = kernedWidth;
          target.spacingAfter = spacingAfter;
          target.inkOffsetX = inkOffsetX;
        }
        lines = run(pass === 9 ? undefined : widths);
      }
    } else {
      lines = run();
    }
    if (!shared) root.addPage(setup);
    const offset = root.storyStart(base) + startY;
    // Pagination uses a vertical stream of column slots. Project it back onto physical
    // pages before publishing line, caret and anchor coordinates to the editor.
    const shiftY = (slot: number) => offset + pages.start(slot - slot % n) / n - pages.start(slot);
    let count = 1;
    for (const line of lines) {
      const slot = line.pageIndex ?? pages.index(line.top);
      const local = paper(slot);
      const dx = columnX(slot);
      if (dx) {
        line.leftBlankWidth += dx;
        line.contentWidth += dx;
        let node = line.startNode;
        for (let i = 0; node && i < line.length; i++, node = node.next) node.data.left += dx;
      }
      count = Math.max(count, local + 1);
      line.pageIndex = base + local;
      line.top += n === 1 ? offset : shiftY(slot);
      result.push(line);
    }
    for (const anchor of view.anchors) {
      const slot = anchor.pageIndex ?? pages.index(anchor.y);
      const local = paper(slot);
      const dy = n === 1 ? offset : shiftY(slot);
      const dx = columnX(slot);
      if (anchor.paragraphTop != null) anchor.paragraphTop += n === 1 ? offset : shiftY(pages.index(anchor.paragraphTop));
      if (anchor.referencePage != null) {
        anchor.referencePage = base + paper(anchor.referencePage);
        count = Math.max(count, local + 1);
      }
      anchor.pageIndex = base + local;
      anchor.y += dy;
      anchor.x += dx;
      anchor.wrapLeft += dx;
      anchor.wrapRight += dx;
      anchor.wrapTop += dy;
      anchor.wrapBottom += dy;
      for (const point of anchor.wrapPolygon ?? []) {
        point.y += dy;
        point.x += dx;
      }
      doc.anchors.push(anchor);
    }
    for (let i = 1; i < count; i++) root.addPage(pageAt(i));
    const lastPage = base + count - 1;
    used = count === 1 ? startY : 0;
    const lastTop = root.storyStart(lastPage);
    for (const line of lines) {
      if (line.pageIndex === lastPage) used = Math.max(used, line.top + line.height - lastTop);
    }
    for (const anchor of view.anchors) {
      if (anchor.pageIndex === lastPage && anchor.wrap !== "none") used = Math.max(used, anchor.wrapBottom - lastTop);
    }
    const gridX = characterPitch(section, baseSize);
    const gridY = sectionGridPitch(section);
    for (let i = 0; i < count; i++) {
      const page = pageAt(i);
      const top = i === 0 ? startY : 0;
      const bottom = i === count - 1 && paragraph && doc.sections[paragraph.data.sectionIndex].breakType === "continuous"
        ? Math.min(used, page.contentHeight) : page.contentHeight;
      (page.gridBands ??= []).push({ top, bottom, x: gridX, y: gridY, columns });
      if (columns && section.columns?.separator) {
        const rules = Array.from({ length: n - 1 }, (_, j) => columnX(j + 1) - columns.gaps[j] / 2);
        if (top === 0 && bottom === page.contentHeight) page.columnRules = rules;
        else if (bottom > top) (page.columnBands ??= []).push({ top, bottom, rules });
      }
    }
  }
  return result;
}
