import { Document } from "../../model/document/Document";
import type { Section } from "../../model/document/Section";
import type { Line } from "../../model/line/Line";
import type { LayoutConstraints } from "../LayoutConstraints";
import { PageSetup } from "../../render/page/PageSetup";
import { PageFlow, needsBlankPage } from "./PageFlow";

export function usesPageLayout(doc: Document, c: LayoutConstraints): boolean {
  return doc.sections.length > 0 && !!c.pageSetup && c.paginate !== false && doc.kind === "body" &&
    (doc.sections.length > 1 || doc.mirrorMargins || doc.evenAndOddHeaders || !!doc.sections[0]?.titlePg);
}

function samePaper(a: Section, b: Section): boolean {
  return a.pageWidthPx === b.pageWidthPx && a.pageHeightPx === b.pageHeightPx;
}

/** 每个独立排版的节在本地坐标中分页。段落和字节点仍来自原文，保留选区和撤销引用。 */
export function layoutSections(
  doc: Document, constraints: LayoutConstraints, root: PageSetup,
  layout: (view: Document, c: LayoutConstraints) => Line[],
): Line[] {
  root.pages = [];
  doc.anchors = [];
  const result: Line[] = [];
  let paragraph = doc.paragraphs.head;
  let word = doc.words.head;
  while (paragraph) {
    const index = paragraph.data.sectionIndex;
    const section = doc.sections[index];
    if (root.pages.length && needsBlankPage(section.breakType, root.pages.length)) {
      const previous = root.pages.at(-1)!.setup;
      const blank = new PageSetup(previous);
      if (doc.mirrorMargins) [blank.leftMargin, blank.rightMargin] = [blank.rightMargin, blank.leftMargin];
      root.addPage(blank, true);
    }
    const base = root.pages.length;
    const setups: PageSetup[] = [];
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
    const view = new Document();
    view.fitDocxCellPunctuation = doc.fitDocxCellPunctuation;
    const start = word;
    let last = index;
    while (paragraph) {
      const p = paragraph.data;
      if (p.sectionIndex !== last) {
        const next = doc.sections[p.sectionIndex];
        if (next.breakType !== "continuous" || !samePaper(section, next)) break;
        last = p.sectionIndex;
      }
      view.paragraphs.append(p);
      while (word && word.data.paragraph === p) word = word.next;
      paragraph = paragraph.next;
    }
    const pages = new PageFlow(Math.max(1, setup.contentHeight), i => pageAt(i).contentHeight);
    const lines = layout(view, {
      ...constraints, pageSetup: undefined, pages, pageAt, pageBase: base, wordRange: { start, end: word },
      contentWidth: setup.contentWidth, contentHeight: pages.height, pageWidth: setup.width, pageHeight: setup.height,
      leftMargin: setup.leftMargin, topMargin: setup.contentTop(), storyTop: setup.contentTop(),
      linePitchPx: setup.linePitchPx,
    });
    root.addPage(setup);
    const offset = root.storyStart(base);
    let count = 1;
    for (const line of lines) {
      const local = line.pageIndex ?? pages.index(line.top);
      count = Math.max(count, local + 1);
      line.pageIndex = base + local;
      line.top += offset;
      result.push(line);
    }
    for (const anchor of view.anchors) {
      const local = anchor.pageIndex ?? pages.index(anchor.y);
      if (anchor.referencePage != null) {
        anchor.referencePage += base;
        count = Math.max(count, local + 1);
      }
      anchor.pageIndex = base + local;
      anchor.y += offset;
      anchor.wrapTop += offset;
      anchor.wrapBottom += offset;
      if (anchor.paragraphTop != null) anchor.paragraphTop += offset;
      for (const point of anchor.wrapPolygon ?? []) point.y += offset;
      doc.anchors.push(anchor);
    }
    for (let i = 1; i < count; i++) root.addPage(pageAt(i));
  }
  return result;
}
