import { StyleSheet, WORD_DEFAULT_PARAGRAPH, WORD_DEFAULT_RUN, type StyleDefinition } from "../../../model/style/StyleSheet";
import { attr, children, first, parseXml } from "../ooxml/XmlQuery";
import { ParagraphPropertiesParser } from "./paragraph/ParagraphPropertiesParser";
import type { ThemeFonts } from "./ThemeFonts";
import { ParseContext } from "./ParseContext";
import { RunPropertiesParser } from "./run/RunPropertiesParser";
import { TableBordersParser } from "./table/TableBordersParser";
import { readInsets } from "./table/TableMetricParser";

export class StyleParser {
  private paragraphProperties = new ParagraphPropertiesParser();
  private runProperties = new RunPropertiesParser();
  private tableBorders = new TableBordersParser();

  parse(xml: string | undefined, theme?: ThemeFonts): StyleSheet {
    const sheet = new StyleSheet();
    if (!xml) {
      sheet.docDefaults = { ...WORD_DEFAULT_PARAGRAPH };
      if (!theme) sheet.docDefaultRun = { ...WORD_DEFAULT_RUN };
      return sheet;
    }
    const doc = parseXml(xml);
    const emptyCtx = new ParseContext();
    const defaults = first(doc.documentElement, "w:docDefaults");
    const pPrDefault = first(first(defaults, "w:pPrDefault"), "w:pPr");
    const rPrDefault = first(first(defaults, "w:rPrDefault"), "w:rPr");
    if (pPrDefault) {
      sheet.docDefaults = this.paragraphProperties.parse(pPrDefault, emptyCtx);
    }
    const fallback = !theme && !first(rPrDefault, "w:rFonts") ? WORD_DEFAULT_RUN : undefined;
    sheet.docDefaultRun = { ...fallback, ...this.runProperties.parse(rPrDefault, theme) };
    for (const style of children(doc.documentElement, "w:style")) {
      const styleId = attr(style, "w:styleId");
      if (!styleId) {
        continue;
      }
      const definition: StyleDefinition = {
        styleId,
        name: attr(first(style, "w:name"), "w:val"),
        type: attr(style, "w:type"),
        basedOn: attr(first(style, "w:basedOn"), "w:val"),
      };
      const pPr = first(style, "w:pPr");
      if (pPr) {
        definition.paragraphAttrs = this.paragraphProperties.parse(pPr, emptyCtx);
      }
      const rPr = first(style, "w:rPr");
      if (rPr) {
        definition.runStyle = this.runProperties.parse(rPr, theme);
      }
      const tblPr = first(style, "w:tblPr");
      if (tblPr) {
        definition.tableBorders = this.tableBorders.parse(tblPr, "w:tblBorders");
        definition.tableCellMargin = readInsets(first(tblPr, "w:tblCellMar"));
      }
      const type = definition.type;
      const isDefault = attr(style, "w:default");
      if (isDefault != null && isDefault !== "0" && isDefault !== "false") {
        if (type == null || type === "paragraph") {
          sheet.defaultParagraphStyleId = styleId;
        } else if (type === "table") {
          sheet.defaultTableStyleId = styleId;
        }
      }
      sheet.add(definition);
    }
    return sheet;
  }
}
