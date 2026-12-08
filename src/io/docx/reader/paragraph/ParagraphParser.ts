import { Block } from "../../../../model/block/Block";
import { Paragraph } from "../../../../model/block/Paragraph";
import { Drawing } from "../../../../model/inline/Drawing";
import { enclosedShapeFromSymbol, parseEnclosedInstruction, type ParsedEnclosedField } from "../../../../model/inline/EnclosedChar";
import { parseMath, serializeElement } from "../math/MathParser";
import { mergeRunStyle } from "../../../../model/style/RunStyle";
import { fieldKind, type FieldKind } from "../../../../model/document/PageLabel";
import { hyperlinkTarget, type TextLink } from "../../../../model/field/TextLink";
import type { RevisionMark } from "../../../../model/review/Review";
import { tocInstructionLevel, tocStyleLevel, type TocHint } from "../../../../model/toc/Toc";
import { markupChildren } from "../../ooxml/MarkupCompatibility";
import { attr, children, first, matchesName, textOf } from "../../ooxml/XmlQuery";
import type { ParseContext } from "../ParseContext";
import { RunParser } from "../run/RunParser";
import { RunPropertiesParser } from "../run/RunPropertiesParser";
import { ParagraphPropertiesParser } from "./ParagraphPropertiesParser";

export class ParagraphParser {
  private properties = new ParagraphPropertiesParser();
  private runs = new RunParser();
  private runProperties = new RunPropertiesParser();

  parse(pNode: Element, ctx: ParseContext): Paragraph {
    const paragraph = new Paragraph(ctx.nextId());
    const pPr = first(pNode, "w:pPr");
    paragraph.attrs = this.properties.parse(pPr, ctx);
    paragraph.documentIndentFontSizePx = ctx.styles.docDefaultRun?.fontSizePx;

    const styleId = paragraph.attrs.styleId ?? (ctx.applyDefaults ? ctx.styles.defaultParagraphStyleId : undefined);
    const fromStyle = styleId ? ctx.styles.getResolved(styleId).runStyle : undefined;
    const bodyRunStyle = ctx.applyDefaults ? mergeRunStyle(ctx.styles.docDefaultRun, fromStyle) : fromStyle;
    const mark = this.properties.parseDirectRun(pPr);
    // Direct properties on pPr/rPr apply to the paragraph mark. Existing
    // text runs still inherit their formatting from the paragraph style.
    if (mark) paragraph.paragraphMarkStyle = this.runProperties.parse(mark, ctx.themeFonts);
    paragraph.inheritedRunStyle = paragraph.paragraphMarkStyle
      ? mergeRunStyle(bodyRunStyle, paragraph.paragraphMarkStyle)
      : bodyRunStyle;

    const probe = this.probe(pNode);
    paragraph.bookmarks = probe.bookmarks;
    if (probe.instruction || probe.fieldEnd || probe.anchor) {
      paragraph.tocHint = { instruction: probe.instruction, fieldEnd: probe.fieldEnd, anchor: probe.anchor };
    }

    const tocEntry = !!tocStyleLevel(styleId, styleId ? ctx.styles.get(styleId)?.name : undefined) ||
      (!!probe.anchor && tocInstructionLevel(probe.instruction) != null);
    const runNodes = this.collectRuns(pNode, ctx, tocEntry);
    if (runNodes.length === 0) {
      paragraph.addBlock(this.runs.parse(pPr ?? pNode, ctx, paragraph.inheritedRunStyle));
      paragraph.blocks[0].text = "";
      return paragraph;
    }

    for (const source of runNodes) {
      if (source.math) {
        const block = mathBlock(source.node);
        if (source.commentIds?.length) block.commentIds = source.commentIds;
        paragraph.addBlock(block);
        continue;
      }
      if (source.enclosed) {
        const block = this.runs.parse(source.node, ctx, bodyRunStyle);
        block.text = source.enclosed.text;
        block.enclosed = source.enclosed.spec;
        block.revision = source.revision;
        if (source.enclosed.baseStyle) {
          block.style = mergeRunStyle(block.style, source.enclosed.baseStyle);
        }
        if (source.commentIds?.length) {
          block.commentIds = source.commentIds;
        }
        paragraph.addBlock(block);
        continue;
      }
      const blocks = this.runs.parseContents(source.node, ctx, bodyRunStyle, tocEntry);
      for (const [index, block] of blocks.entries()) {
        if (source.field) {
          block.field = source.field;
          block.fieldInstr = source.instr;
          block.startsField = source.startsField && index === 0;
        }
        if (source.link) {
          block.link = source.link;
          if (!tocEntry) {
            if (!block.style.color) {
              block.style.color = "#0563C1";
            }
            if (!block.style.underline || block.style.underline === "none") {
              block.style.underline = "single";
            }
          }
        }
        if (source.revision) {
          block.revision = source.revision;
        }
        if (source.commentIds?.length) {
          block.commentIds = source.commentIds;
        }
        if (block.drawing?.position === "anchor") {
          paragraph.hasAnchor = true;
        }
        paragraph.addBlock(block);
      }
    }
    return paragraph;
  }

  private collectRuns(pNode: Element, ctx: ParseContext, tocEntry = false): RunSource[] {
    const runs: RunSource[] = [];
    const openComments = ctx.openCommentIds;
    let instruction = "";
    let instrRuns: { node: Element; text: string }[] = [];
    let active: FieldKind | undefined;
    let inResult = false;
    let sawResult = false;
    for (const child of markupChildren(pNode)) {
      if (matchesName(child, "m:oMath") || matchesName(child, "m:oMathPara")) {
        runs.push({ node: child, math: true, commentIds: openComments.slice() });
        continue;
      }
      if (matchesName(child, "w:commentRangeStart")) {
        const id = attr(child, "w:id");
        if (id && !openComments.includes(id)) {
          openComments.push(id);
        }
        continue;
      }
      if (matchesName(child, "w:commentRangeEnd")) {
        const id = attr(child, "w:id");
        const at = id ? openComments.indexOf(id) : -1;
        if (at >= 0) {
          openComments.splice(at, 1);
        }
        continue;
      }
      if (matchesName(child, "w:ins") || matchesName(child, "w:del")) {
        const revision = revisionOf(child);
        for (const run of this.collectRuns(child, ctx, tocEntry)) runs.push({ ...run, revision: run.revision ?? revision });
        continue;
      }
      if (matchesName(child, "w:r")) {
        const marker = fieldMarker(child);
        if (marker === "begin") {
          instruction = "";
          instrRuns = [];
          active = undefined;
          inResult = false;
          sawResult = false;
          continue;
        }
        if (marker === "instr") {
          const text = textOf(first(child, "w:instrText"));
          instruction += text;
          instrRuns.push({ node: child, text });
          active = fieldKind(instruction) ?? active;
          continue;
        }
        if (marker === "separate") {
          inResult = true;
          active = fieldKind(instruction) ?? active;
          continue;
        }
        if (marker === "end") {
          if (!sawResult) {
            const enclosed = this.enclosedFromInstr(instruction, instrRuns);
            if (enclosed) {
              runs.push({
                node: enclosed.styleNode,
                commentIds: openComments.slice(),
                enclosed: enclosed.parsed,
              });
            }
          }
          inResult = false;
          sawResult = false;
          active = undefined;
          instruction = "";
          instrRuns = [];
          continue;
        }
        const startsField = inResult && !sawResult;
        if (inResult) {
          sawResult = true;
        }
        runs.push({ node: child, startsField, commentIds: openComments.slice(), ...markedRun(inResult, active, instruction) });
        continue;
      }
      if (matchesName(child, "w:customXml") || matchesName(child, "w:smartTag")) {
        runs.push(...this.collectRuns(child, ctx, tocEntry));
        continue;
      }
      if (matchesName(child, "w:hyperlink")) {
        const link = linkFromElement(child, ctx);
        if (tocEntry) {
          runs.push(...this.collectRuns(child, ctx, tocEntry).map((run) => ({ ...run, link: run.link ?? link })));
        } else {
          runs.push(...this.nestedRuns(child).map((node) => ({ node, link, commentIds: openComments.slice() })));
        }
        continue;
      }
      if (matchesName(child, "w:sdt")) {
        runs.push(...this.nestedRuns(child).map((node) => ({ node, commentIds: openComments.slice() })));
        continue;
      }
      if (matchesName(child, "w:fldSimple")) {
        const instr = attr(child, "w:instr") ?? "";
        const nested = children(child, "w:r");
        const enclosed = parseEnclosedInstruction(instr);
        if (enclosed && !nested.length) {
          runs.push({ node: child, commentIds: openComments.slice(), enclosed });
          continue;
        }
        const marked = markedRun(true, fieldKind(instr), instr);
        for (const [index, run] of nested.entries()) {
          runs.push({ node: run, startsField: index === 0, commentIds: openComments.slice(), ...marked });
        }
      }
    }
    return runs;
  }

  private enclosedFromInstr(
    instruction: string,
    instrRuns: { node: Element; text: string }[],
  ): { parsed: ParsedEnclosedField & { baseStyle?: ReturnType<RunPropertiesParser["parse"]> }; styleNode: Element } | null {
    if (!instrRuns.length) {
      return null;
    }
    const symbolEntry = instrRuns.find((entry) =>
      [...entry.text].some((ch) => enclosedShapeFromSymbol(ch) != null),
    );
    const textEntry = instrRuns.find(
      (entry) => entry !== symbolEntry && entry.text.trim() !== ")" && entry.text.trim() !== "",
    );
    const symbolStyle = symbolEntry ? this.runProperties.parse(first(symbolEntry.node, "w:rPr")) : undefined;
    const textStyle = textEntry ? this.runProperties.parse(first(textEntry.node, "w:rPr")) : undefined;
    const symbolPt = symbolStyle?.fontSizeHalfPoint != null ? symbolStyle.fontSizeHalfPoint / 2 : undefined;
    const textPt = textStyle?.fontSizeHalfPoint != null ? textStyle.fontSizeHalfPoint / 2 : undefined;
    const parsed = parseEnclosedInstruction(instruction, symbolPt, textPt);
    if (!parsed) {
      return null;
    }
    const baseStyle =
      parsed.spec.mode === "shrink" &&
      symbolStyle?.fontSizeHalfPoint != null &&
      (textStyle?.fontSizeHalfPoint == null || symbolStyle.fontSizeHalfPoint > textStyle.fontSizeHalfPoint)
        ? { fontSizePx: symbolStyle.fontSizePx, fontSizeHalfPoint: symbolStyle.fontSizeHalfPoint }
        : undefined;
    return {
      parsed: { ...parsed, baseStyle },
      styleNode: textEntry?.node ?? symbolEntry?.node ?? instrRuns[0].node,
    };
  }

  private probe(pNode: Element): TocHint & { bookmarks: string[] } {
    const bookmarks = children(pNode, "w:bookmarkStart")
      .map((el) => attr(el, "w:name"))
      .filter((name): name is string => !!name);
    const instructions: string[] = [];
    let fieldEnd = false;
    let anchor: string | undefined;
    const walk = (node: Element): void => {
      for (const child of markupChildren(node)) {
        if (matchesName(child, "w:hyperlink")) {
          anchor = anchor ?? attr(child, "w:anchor");
        }
        if (matchesName(child, "w:fldSimple")) {
          const instr = attr(child, "w:instr");
          if (instr) {
            instructions.push(instr);
          }
        }
        if (matchesName(child, "w:instrText")) {
          const text = textOf(child).trim();
          if (text) {
            instructions.push(text);
          }
        }
        if (matchesName(child, "w:fldChar") && attr(child, "w:fldCharType") === "end") {
          fieldEnd = true;
        }
        walk(child);
      }
    };
    walk(pNode);
    return { bookmarks, instruction: instructions.join(" "), fieldEnd, anchor };
  }

  private nestedRuns(node: Element): Element[] {
    const found = children(node, "w:r");
    if (found.length > 0) {
      return found;
    }
    const content = first(node, "w:sdtContent");
    return content ? children(content, "w:r") : [];
  }
}

interface RunSource {
  node: Element;
  field?: FieldKind;
  instr?: string;
  startsField?: boolean;
  link?: TextLink;
  revision?: RevisionMark;
  commentIds?: string[];
  math?: boolean;
  enclosed?: ParsedEnclosedField & { baseStyle?: ReturnType<RunPropertiesParser["parse"]> };
}

function mathBlock(node: Element): Block {
  const block = new Block();
  block.math = parseMath(node);
  block.mathXml = serializeElement(node);
  const drawing = new Drawing();
  drawing.width = 16;
  drawing.height = 18;
  block.drawing = drawing;
  return block;
}

function revisionOf(node: Element): RevisionMark {
  return {
    kind: matchesName(node, "w:del") ? "del" : "ins",
    id: attr(node, "w:id") ?? "0",
    author: attr(node, "w:author"),
    date: attr(node, "w:date"),
  };
}

function markedRun(inResult: boolean, kind: FieldKind | undefined, instruction: string): Pick<RunSource, "field" | "instr" | "link"> {
  if (!inResult) {
    return {};
  }
  const link = hyperlinkTarget(instruction);
  if (link || kind === "HYPERLINK") {
    return { link };
  }
  if (!kind) {
    return {};
  }
  return { field: kind, instr: instruction.trim() || kind };
}

function linkFromElement(node: Element, ctx: ParseContext): TextLink | undefined {
  const anchor = attr(node, "w:anchor");
  const relId = attr(node, "r:id");
  const target = relId ? ctx.relationships.get(relId) : undefined;
  const url = target ? decodeTarget(target) : undefined;
  if (!anchor && !url) {
    return undefined;
  }
  return { anchor: anchor || undefined, url: url || undefined };
}

function decodeTarget(target: string): string {
  try {
    return decodeURI(target);
  } catch {
    return target;
  }
}

function fieldMarker(run: Element): "begin" | "separate" | "end" | "instr" | undefined {
  const kind = attr(first(run, "w:fldChar"), "w:fldCharType");
  if (kind === "begin" || kind === "separate" || kind === "end") {
    return kind;
  }
  if (first(run, "w:instrText")) {
    return "instr";
  }
  return undefined;
}
