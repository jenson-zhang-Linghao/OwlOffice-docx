import { Block } from "../../../../model/block/Block";
import type { AsianBrackets, AsianLayoutSpec } from "../../../../model/inline/AsianLayout";
import { mergeRunStyle, type RunStyle } from "../../../../model/style/RunStyle";
import { parseNumber, twipToPx } from "../../../../shared/units";
import { compatibleBranch, markupChildren } from "../../ooxml/MarkupCompatibility";
import { attr, descendants, first, matchesName, textOf } from "../../ooxml/XmlQuery";
import { DrawingParser } from "../drawing/DrawingParser";
import type { ParseContext } from "../ParseContext";
import { RunPropertiesParser } from "./RunPropertiesParser";

const RUN_CONTENT = new Set([
  "t", "delText", "tab", "br", "cr", "noBreakHyphen", "softHyphen",
  "drawing", "pict", "object", "AlternateContent", "footnoteReference", "endnoteReference", "commentReference",
]);

export class RunParser {
  private properties = new RunPropertiesParser();
  private drawings = new DrawingParser();

  parseContents(rNode: Element, ctx: ParseContext, inherited?: RunStyle, tocEntry = false): Block[] {
    const contents = markupChildren(rNode, true).filter((child) => RUN_CONTENT.has(child.localName));
    if (contents.length === 0) return [this.parse(rNode, ctx, inherited, tocEntry)];
    return contents.map((content) => this.parse(rNode, ctx, inherited, tocEntry, content));
  }

  parse(rNode: Element, ctx: ParseContext, inherited?: RunStyle, tocEntry = false, content?: Element): Block {
    const block = new Block();
    const rPr = first(rNode, "w:rPr");
    const styleId = attr(first(rPr, "w:rStyle"), "w:val");
    // Word 用目录段落和直接格式绘制域结果，Hyperlink 字符样式只保留其引用。
    const tocLinkStyle = tocEntry && styleId && ctx.styles.get(styleId)?.name?.toLowerCase() === "hyperlink";
    const base = styleId && !tocLinkStyle ? mergeRunStyle(inherited, ctx.styles.getResolved(styleId).runStyle) : inherited;
    block.style = mergeRunStyle(base, this.properties.parse(rPr, ctx.themeFonts));
    if (styleId) {
      block.style.characterStyleId = styleId;
    }
    const asian = parseAsianLayout(rPr);
    if (asian) {
      block.asianLayout = asian;
    }

    const container = content ?? rNode;
    const pick = (name: string) => content && matchesName(content, name) ? content : first(container, name);
    const text = pick("w:t") ?? pick("w:delText");
    if (text) {
      block.text = textOf(text);
    }
    const footnote = pick("w:footnoteReference");
    if (footnote) {
      block.footnoteId = attr(footnote, "w:id");
    }
    const endnote = pick("w:endnoteReference");
    if (endnote) block.endnoteId = attr(endnote, "w:id");
    const comment = pick("w:commentReference");
    if (comment) {
      block.commentRef = attr(comment, "w:id");
    }

    const tab = pick("w:tab");
    if (tab && !block.text) {
      block.text = "\t";
    }

    if (pick("w:noBreakHyphen")) block.text = "\u2011";
    if (pick("w:softHyphen")) block.text = "\u00ad";

    const br = pick("w:br") ?? pick("w:cr");
    if (br) {
      block.charType = attr(br, "w:type") ?? "textWrapping";
      if (block.charType === "textWrapping" && !block.text) block.text = "\n";
    }

    const alternate = pick("mc:AlternateContent");
    const branch = alternate ? compatibleBranch(alternate) : undefined;
    const fallback = first(alternate, "mc:Fallback");
    const drawingNode = pick("w:drawing") ?? (alternate
      ? first(branch ?? null, "w:drawing")
      : descendants(container, "w:drawing")[0]);
    if (drawingNode) {
      const drawing = this.drawings.parse(drawingNode, ctx);
      if (drawing) {
        block.drawing = drawing;
      }
    }
    const object = pick("w:object") ?? first(fallback, "w:object");
    if (object) {
      block.drawing = this.drawings.parseObject(object, ctx, block.drawing);
    }
    if (!block.drawing) {
      const pict = pick("w:pict") ?? (alternate
        ? first(branch ?? fallback, "w:pict") ?? first(fallback, "w:pict")
        : descendants(container, "w:pict")[0]);
      if (pict) {
        const drawing = this.drawings.parsePict(pict, ctx);
        if (drawing) {
          block.drawing = drawing;
        }
      }
    }

    return block;
  }
}

function parseAsianLayout(rPr: Element | null): AsianLayoutSpec | undefined {
  if (!rPr) {
    return undefined;
  }
  const fit = first(rPr, "w:fitText");
  if (fit) {
    const val = parseNumber(attr(fit, "w:val"));
    if (val != null && val > 0) {
      return { kind: "fitWidth", fitWidthPx: twipToPx(val) };
    }
  }
  const east = first(rPr, "w:eastAsianLayout");
  if (!east) {
    return undefined;
  }
  const combine = attr(east, "w:combine");
  if (combine === "1" || combine === "true" || combine === "on") {
    const brackets = attr(east, "w:combineBrackets") as AsianBrackets | undefined;
    if (brackets != null) {
      return { kind: "twoInOne", brackets };
    }
    return { kind: "combine" };
  }
  const vert = attr(east, "w:vert");
  if (vert === "1" || vert === "true" || vert === "on") {
    const compress = attr(east, "w:vertCompress");
    return { kind: "tatechuyoko", compress: compress !== "0" && compress !== "false" };
  }
  return undefined;
}
