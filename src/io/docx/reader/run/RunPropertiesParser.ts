import { halfPointToPx, parseNumber } from "../../../../shared/units";
import type { RunStyle } from "../../../../model/style/RunStyle";
import { attr, first } from "../../ooxml/XmlQuery";

export class RunPropertiesParser {
  parse(rPr: Element | null): RunStyle {
    if (!rPr) {
      return {};
    }
    const style: RunStyle = {};
    const fonts = first(rPr, "w:rFonts");
    if (fonts) {
      for (const [key, name] of [
        ["wHint", "w:hint"], ["wAscii", "w:ascii"], ["wEastAsia", "w:eastAsia"],
        ["wCs", "w:cs"], ["wHAnsi", "w:hAnsi"],
      ] as const) {
        const value = attr(fonts, name);
        if (value) style[key] = value;
      }
    }
    const scale = parseNumber(attr(first(rPr, "w:w"), "w:val"));
    if (scale != null && scale >= 1 && scale <= 600) {
      style.characterScale = scale;
    }

    const color = attr(first(rPr, "w:color"), "w:val");
    if (color) {
      style.color = color === "auto" ? "#000000" : `#${color}`;
    }

    const sz = attr(first(rPr, "w:sz"), "w:val") ?? attr(first(rPr, "w:szCs"), "w:val");
    const halfPoint = parseNumber(sz);
    if (halfPoint != null) {
      style.fontSizeHalfPoint = halfPoint;
      style.fontSizePx = halfPointToPx(halfPoint);
    }

    const fill = attr(first(rPr, "w:shd"), "w:fill");
    if (fill && fill !== "auto") {
      style.backgroundColor = `#${fill}`;
    }

    const highlight = attr(first(rPr, "w:highlight"), "w:val");
    if (highlight) {
      style.highlight = highlight;
    }

    const bold = first(rPr, "w:b");
    if (bold) {
      style.bold = attr(bold, "w:val") !== "0";
    }

    const italic = first(rPr, "w:i");
    if (italic) {
      style.italic = attr(italic, "w:val") !== "0";
    }
    const smallCaps = first(rPr, "w:smallCaps");
    if (smallCaps) {
      const value = attr(smallCaps, "w:val");
      style.smallCaps = value !== "0" && value !== "off" && value !== "false";
    }

    const underline = attr(first(rPr, "w:u"), "w:val");
    if (underline) {
      style.underline = underline;
    }

    if (first(rPr, "w:dstrike")) {
      style.strike = "double";
    } else if (first(rPr, "w:strike")) {
      style.strike = "single";
    }

    const vert = attr(first(rPr, "w:vertAlign"), "w:val");
    if (vert === "superscript" || vert === "subscript") {
      style.vertAlign = vert;
    }

    return style;
  }
}
