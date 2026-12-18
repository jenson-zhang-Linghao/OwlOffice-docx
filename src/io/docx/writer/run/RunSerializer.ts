import { pxToPt, pxToTwip } from "../../../../shared/units";
import type { Block } from "../../../../model/block/Block";
import type { AsianLayoutSpec } from "../../../../model/inline/AsianLayout";
import type { RunStyle } from "../../../../model/style/RunStyle";
import { escapeXml, hexColor } from "../../ooxml/XmlEscape";
import { DrawingSerializer } from "../drawing/DrawingSerializer";
import type { PartAssets } from "../package/PartAssets";

export class RunSerializer {
  private readonly drawings = new DrawingSerializer();

  serialize(block: Block, assets?: PartAssets): string {
    if (block.mathXml) {
      return block.mathXml;
    }
    if (block.drawing) {
      return this.drawings.serialize(block.drawing, assets) ?? "";
    }
    if (block.footnoteId || block.endnoteId) {
      const kind = block.footnoteId ? "footnote" : "endnote";
      return `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${escapeXml((block.footnoteId ?? block.endnoteId)!)}"/></w:r>`;
    }
    if (block.commentRef) {
      return `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:commentReference w:id="${escapeXml(block.commentRef)}"/></w:r>`;
    }
    const rPr = this.properties(block.style, block.asianLayout);
    const text = block.revision?.kind === "del" ? this.deleted(block.text) : this.text(block.text);
    const br = block.charType === "page" || block.charType === "column" ? `<w:br w:type="${block.charType}"/>` : "";
    if (!text && !rPr && !br) {
      return "";
    }
    return `<w:r>${rPr}${br}${text || (br ? "" : "<w:t></w:t>")}</w:r>`;
  }

  propertiesOf(style: RunStyle | undefined): string {
    return style ? this.properties(style) : "";
  }

  private deleted(value: string): string {
    if (!value) {
      return "";
    }
    const preserve = /^\s|\s$/.test(value) || value.includes("  ");
    const space = preserve ? ` xml:space="preserve"` : "";
    return `<w:delText${space}>${escapeXml(value)}</w:delText>`;
  }

  private text(value: string): string {
    if (!value) {
      return "";
    }
    return value.split(/([\t\n\u2011\u00ad])/u).map((part) => {
      if (!part) return "";
      if (part === "\t") return "<w:tab/>";
      if (part === "\n") return "<w:br/>";
      if (part === "\u2011") return "<w:noBreakHyphen/>";
      if (part === "\u00ad") return "<w:softHyphen/>";
      const preserve = /^\s|\s$/.test(part) || part.includes("  ");
      const space = preserve ? ' xml:space="preserve"' : "";
      return `<w:t${space}>${escapeXml(part)}</w:t>`;
    }).join("");
  }

  private properties(style: RunStyle, asianLayout?: AsianLayoutSpec): string {
    const parts: string[] = [];
    if (style.characterStyleId) {
      parts.push(`<w:rStyle w:val="${escapeXml(style.characterStyleId)}"/>`);
    }
    const family = style.fontFamily || style.wEastAsia || style.wAscii || style.wHAnsi;
    const hint = style.wHint ? ` w:hint="${escapeXml(style.wHint)}"` : "";
    if (family) {
      const ascii = escapeXml(style.wAscii || family);
      const east = escapeXml(style.wEastAsia || family);
      const hAnsi = escapeXml(style.wHAnsi || family);
      const cs = escapeXml(style.wCs || family);
      parts.push(`<w:rFonts w:ascii="${ascii}" w:hAnsi="${hAnsi}" w:eastAsia="${east}" w:cs="${cs}"${hint}/>`);
    } else if (hint) {
      parts.push(`<w:rFonts${hint}/>`);
    }
    if (style.bold != null) {
      parts.push(style.bold ? "<w:b/>" : '<w:b w:val="0"/>');
    }
    if (style.italic != null) {
      parts.push(style.italic ? "<w:i/>" : '<w:i w:val="0"/>');
    }
    if (style.smallCaps != null) {
      parts.push(style.smallCaps ? "<w:smallCaps/>" : '<w:smallCaps w:val="0"/>');
    }
    if (style.strike === "double") {
      parts.push("<w:dstrike/>");
    } else if (style.strike) {
      parts.push("<w:strike/>");
    }
    const color = hexColor(style.color);
    if (color) {
      parts.push(`<w:color w:val="${color}"/>`);
    }
    if (style.characterSpacingTwip != null) {
      parts.push(`<w:spacing w:val="${Math.round(style.characterSpacingTwip)}"/>`);
    }
    if (style.characterScale != null) {
      parts.push(`<w:w w:val="${Math.round(style.characterScale)}"/>`);
    }
    if (style.kerningHalfPoint != null) {
      parts.push(`<w:kern w:val="${Math.round(style.kerningHalfPoint)}"/>`);
    }
    const half = this.halfPoint(style);
    if (half != null) {
      parts.push(`<w:sz w:val="${half}"/>`);
    }
    const complexHalf = style.fontSizeCsHalfPoint ?? half;
    if (complexHalf != null) {
      parts.push(`<w:szCs w:val="${Math.round(complexHalf)}"/>`);
    }
    const fill = hexColor(style.backgroundColor);
    if (fill) {
      parts.push(`<w:shd w:val="clear" w:fill="${fill}"/>`);
    }
    if (style.highlight && !style.highlight.startsWith("#") && style.highlight !== "none") {
      parts.push(`<w:highlight w:val="${escapeXml(style.highlight)}"/>`);
    }
    if (style.underline) {
      parts.push(`<w:u w:val="${escapeXml(style.underline)}"/>`);
    }
    if (style.vertAlign) {
      parts.push(`<w:vertAlign w:val="${style.vertAlign}"/>`);
    }
    if (style.rtl != null) parts.push(style.rtl ? "<w:rtl/>" : '<w:rtl w:val="0"/>');
    if (style.complexScript != null) parts.push(style.complexScript ? "<w:cs/>" : '<w:cs w:val="0"/>');
    if (style.eastAsiaLanguage) parts.push(`<w:lang w:eastAsia="${escapeXml(style.eastAsiaLanguage)}"/>`);
    if (asianLayout) {
      const xml = asianLayoutXml(asianLayout);
      if (xml) {
        parts.push(xml);
      }
    }
    return parts.length ? `<w:rPr>${parts.join("")}</w:rPr>` : "";
  }

  private halfPoint(style: RunStyle): number | undefined {
    if (style.fontSizeHalfPoint != null) {
      return Math.round(style.fontSizeHalfPoint);
    }
    if (style.fontSizePx != null) {
      return Math.round(pxToPt(style.fontSizePx) * 2);
    }
    return undefined;
  }
}

function asianLayoutXml(spec: AsianLayoutSpec): string {
  if (spec.kind === "fitWidth") {
    const val = Math.max(120, pxToTwip(spec.fitWidthPx ?? 48));
    return `<w:fitText w:val="${val}"/>`;
  }
  if (spec.kind === "combine") {
    return `<w:eastAsianLayout w:combine="1"/>`;
  }
  if (spec.kind === "twoInOne") {
    const brackets = spec.brackets ?? "none";
    return `<w:eastAsianLayout w:combine="1" w:combineBrackets="${escapeXml(brackets)}"/>`;
  }
  if (spec.kind === "tatechuyoko") {
    const compress = spec.compress !== false ? "1" : "0";
    return `<w:eastAsianLayout w:vert="1" w:vertCompress="${compress}"/>`;
  }
  return "";
}
