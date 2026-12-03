import { halfPointToPx, parseNumber } from "../../../../shared/units";
import type { RunStyle } from "../../../../model/style/RunStyle";
import { readHalfPoints, readTwips } from "../../ooxml/OoxmlUnits";
import type { ThemeFonts } from "../ThemeFonts";
import { attr, first } from "../../ooxml/XmlQuery";

export class RunPropertiesParser {
  parse(rPr: Element | null, theme?: ThemeFonts): RunStyle {
    if (!rPr) {
      return {};
    }
    const style: RunStyle = {};
    const lang = first(rPr, "w:lang");
    const local = { eastAsia: attr(lang, "w:eastAsia"), bidi: attr(lang, "w:bidi") };
    if (local.eastAsia) style.eastAsiaLanguage = local.eastAsia;
    const complex = first(rPr, "w:cs");
    const rtl = first(rPr, "w:rtl");
    if (complex) style.complexScript = on(attr(complex, "w:val"));
    if (rtl) style.rtl = on(attr(rtl, "w:val"));
    const fonts = first(rPr, "w:rFonts");
    if (fonts) {
      const hint = attr(fonts, "w:hint");
      if (hint) style.wHint = hint;
      for (const [key, name] of [
        ["wAscii", "ascii"], ["wEastAsia", "eastAsia"], ["wCs", "cs"], ["wHAnsi", "hAnsi"],
      ] as const) {
        const reference = attr(fonts, `w:${name}Theme`) ?? (name === "cs" ? attr(fonts, "w:cstheme") : undefined);
        const value = theme?.resolve(reference, local) ?? attr(fonts, `w:${name}`);
        if (value) style[key] = value;
      }
    }
    const scale = parseNumber(attr(first(rPr, "w:w"), "w:val"));
    if (scale != null && scale >= 1 && scale <= 600) {
      style.characterScale = scale;
    }

    const spacing = readTwips(attr(first(rPr, "w:spacing"), "w:val"));
    if (spacing != null) style.characterSpacingTwip = spacing;
    const kerning = readHalfPoints(attr(first(rPr, "w:kern"), "w:val"));
    if (kerning != null && kerning >= 0) style.kerningHalfPoint = kerning;

    const color = attr(first(rPr, "w:color"), "w:val");
    if (color) {
      style.color = color === "auto" ? "#000000" : `#${color}`;
    }

    const complexSize = readHalfPoints(attr(first(rPr, "w:szCs"), "w:val"));
    if (complexSize != null) style.fontSizeCsHalfPoint = complexSize;
    const sz = attr(first(rPr, "w:sz"), "w:val");
    const halfPoint = readHalfPoints(sz);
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
      style.bold = on(attr(bold, "w:val"));
    }

    const italic = first(rPr, "w:i");
    if (italic) {
      style.italic = on(attr(italic, "w:val"));
    }
    const smallCaps = first(rPr, "w:smallCaps");
    if (smallCaps) {
      const value = attr(smallCaps, "w:val");
      style.smallCaps = on(value);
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
    if (vert === "superscript" || vert === "subscript" || vert === "baseline") {
      style.vertAlign = vert;
    }

    return style;
  }
}

function on(value: string | undefined): boolean {
  return value !== "0" && value !== "off" && value !== "false";
}
