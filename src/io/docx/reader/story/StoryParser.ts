import { Document } from "../../../../model/document/Document";
import type { DocumentKind } from "../../../../model/document/DocumentKind";
import { isCoverTemplate, type CoverTemplateId } from "../../../../model/document/CoverPage";
import { COVER_BREAK_TAG, COVER_TAG_PREFIX } from "../../ooxml/CoverPageTag";
import { markupChildren } from "../../ooxml/MarkupCompatibility";
import { attr, first, matchesName } from "../../ooxml/XmlQuery";
import { bindDocumentToc } from "../../../../model/toc/Toc";
import { ParagraphParser } from "../paragraph/ParagraphParser";
import type { ParseContext } from "../ParseContext";
import { TableParser } from "../table/TableParser";

/**
 * 任意故事容器的共用解析：w:body / w:hdr / w:ftr / w:tc / w:sdtContent
 * 只认子级的 w:p 与 w:tbl，再递归同一套逻辑。
 */
export class StoryParser {
  private paragraphs = new ParagraphParser();
  private tables = new TableParser();

  parseRoot(
    root: Element | null,
    ctx: ParseContext,
    kind: DocumentKind,
    partName?: string,
  ): Document {
    const document = new Document();
    document.kind = kind;
    document.partName = partName;
    document.styles = ctx.styles;
    document.numbering = ctx.numbering;
    if (root) {
      const previous = ctx.openCommentIds;
      if (kind !== "cell") ctx.openCommentIds = [];
      try {
        this.parseChildren(root, ctx, document);
      } finally {
        ctx.openCommentIds = previous;
      }
    }
    bindDocumentToc(document);
    return document;
  }

  parseChildren(parent: Element, ctx: ParseContext, target: Document, cover?: CoverTemplateId, redundantBreak?: Element): void {
    for (const child of markupChildren(parent)) {
      if (child === redundantBreak) continue;
      if (matchesName(child, "w:p")) {
        const paragraph = this.paragraphs.parse(child, ctx);
        paragraph.coverTemplate = cover;
        target.addParagraph(paragraph);
        continue;
      }
      if (matchesName(child, "w:tbl")) {
        const paragraph = this.tables.parse(child, ctx);
        paragraph.coverTemplate = cover;
        target.addParagraph(paragraph);
        continue;
      }
      if (matchesName(child, "w:customXml") || matchesName(child, "w:smartTag")) {
        this.parseChildren(child, ctx, target, cover);
        continue;
      }
      if (matchesName(child, "w:sdt")) {
        const content = first(child, "w:sdtContent");
        if (content) {
          const tag = attr(first(first(child, "w:sdtPr"), "w:tag"), "w:val") ?? "";
          if (cover && tag === COVER_BREAK_TAG && isCoverBreak(content)) {
            continue;
          }
          const id = tag.startsWith(COVER_TAG_PREFIX) ? tag.slice(COVER_TAG_PREFIX.length) : "";
          const frontCover = target.kind === "body" && !target.paragraphs.head && isCoverTemplate(id) ? id : undefined;
          const duplicate = target.kind === "body" ? coverBreakFollowedBySection(child, content) : undefined;
          this.parseChildren(content, ctx, target, cover ?? frontCover, duplicate);
        }
      }
    }
  }
}

function coverBreakFollowedBySection(control: Element, content: Element): Element | undefined {
  const part = first(first(control, "w:sdtPr"), "w:docPartObj");
  if (attr(first(part, "w:docPartGallery"), "w:val")?.toLowerCase() !== "cover pages") return;
  const paragraph = content.lastElementChild;
  if (!paragraph || !matchesName(paragraph, "w:p")) return;
  const runs = Array.from(paragraph.children).filter((node) => !matchesName(node, "w:pPr"));
  const run = runs[0];
  if (runs.length !== 1 || !matchesName(run, "w:r") || run.children.length !== 1 ||
      attr(first(run, "w:br"), "w:type") !== "page") return;

  const next = control.nextElementSibling;
  if (!next || !matchesName(next, "w:p") || next.children.length !== 1) return;
  const section = first(first(next, "w:pPr"), "w:sectPr");
  const type = attr(first(section, "w:type"), "w:val");
  // The empty section end supplies the same page transition as the cover's final break.
  return section && (!type || type === "nextPage") ? paragraph : undefined;
}

function isCoverBreak(content: Element): boolean {
  const paragraph = first(content, "w:p");
  return content.children.length === 1 && paragraph?.children.length === 1 && !!first(first(paragraph, "w:pPr"), "w:pageBreakBefore");
}
