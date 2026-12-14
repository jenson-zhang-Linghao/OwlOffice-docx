import { flagOn } from "../../../../model/style/ParagraphAttrs";
import type { SectionBreak } from "../../../../model/document/PageLabel";
import { parseNumber, twipToPx } from "../../../../shared/units";
import type { Section } from "../../../../model/document/Section";
import { readTwips } from "../../ooxml/OoxmlUnits";
import { attr, children, first } from "../../ooxml/XmlQuery";

export class SectionPropertiesParser {
  apply(sectPr: Element, section: Section): void {
    const size = first(sectPr, "w:pgSz");
    const orientation = attr(size, "w:orient");
    if (orientation === "landscape" || orientation === "portrait") section.orientation = orientation;
    const width = readTwips(attr(size, "w:w"));
    const height = readTwips(attr(size, "w:h"));
    if (width != null) {
      section.pageWidthPx = twipToPx(width);
    }
    if (height != null) {
      section.pageHeightPx = twipToPx(height);
    }

    const margin = first(sectPr, "w:pgMar");
    const left = readTwips(attr(margin, "w:left"));
    const right = readTwips(attr(margin, "w:right"));
    const top = readTwips(attr(margin, "w:top"));
    const bottom = readTwips(attr(margin, "w:bottom"));
    const header = readTwips(attr(margin, "w:header"));
    const footer = readTwips(attr(margin, "w:footer"));
    if (left != null) {
      section.leftMarginPx = twipToPx(left);
    }
    if (right != null) {
      section.rightMarginPx = twipToPx(right);
    }
    if (top != null) {
      section.topMarginPx = twipToPx(top);
    }
    if (bottom != null) {
      section.bottomMarginPx = twipToPx(bottom);
    }
    if (header != null) {
      section.headerFromEdgePx = twipToPx(header);
    }
    if (footer != null) {
      section.footerFromEdgePx = twipToPx(footer);
    }

    const gutter = readTwips(attr(margin, "w:gutter"));
    if (gutter != null && gutter >= 0) section.gutterPx = twipToPx(gutter);
    const rtlGutter = first(sectPr, "w:rtlGutter");
    section.rtlGutter = !!rtlGutter && flagOn(attr(rtlGutter, "w:val") ?? "1");

    const titlePg = first(sectPr, "w:titlePg");
    if (titlePg) {
      const value = attr(titlePg, "w:val");
      section.titlePg = value == null || value === "1" || value === "on" || value === "true";
    }

    section.breakType = sectionBreak(attr(first(sectPr, "w:type"), "w:val"));
    const numbering = first(sectPr, "w:pgNumType");
    section.pageNumFmt = attr(numbering, "w:fmt");
    const start = parseNumber(attr(numbering, "w:start"));
    if (start != null) {
      section.pageNumStart = start;
    }

    const grid = first(sectPr, "w:docGrid");
    section.docGridType = attr(grid, "w:type");
    section.gridCharSpace = parseNumber(attr(grid, "w:charSpace"));
    const cols = first(sectPr, "w:cols");
    if (cols) {
      const px = (node: Element, key: string) => {
        const value = readTwips(attr(node, key));
        return value == null ? undefined : twipToPx(value);
      };
      const flag = (key: string) => {
        const value = attr(cols, key);
        return value == null ? undefined : flagOn(value);
      };
      section.columns = {
        count: parseNumber(attr(cols, "w:num")),
        equalWidth: flag("w:equalWidth"),
        separator: flag("w:sep"),
        spacingPx: px(cols, "w:space"),
        items: children(cols, "w:col").map(col => ({ widthPx: px(col, "w:w"), spacingPx: px(col, "w:space") })),
      };
    }
    const pitch = readTwips(attr(grid, "w:linePitch"));
    if (pitch != null && pitch > 0) {
      section.linePitchPx = twipToPx(pitch);
    }
  }
}

function sectionBreak(value: string | undefined): SectionBreak {
  if (value === "nextColumn" || value === "continuous" || value === "evenPage" || value === "oddPage") {
    return value;
  }
  return "nextPage";
}
