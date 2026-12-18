import type { Document } from "../../model/document/Document";
import { blockField } from "./DocFields";
import { importWarnings } from "./DocMetadata";

/** Known losses when rebuilding a binary DOC. Fatal constraints still throw in DocWriter. */
export function docSaveWarnings(doc: Document): string[] {
  const warnings = new Set(importWarnings(doc));
  const visited = new Set<Document>();
  function check(story: Document) {
    if (visited.has(story)) return;
    visited.add(story);
    for (const p of story.paragraphs.toArray()) {
      if (p.table) {
        const table = p.table;
        if (table.anchorType && !table.anchorSet) warnings.add("浮动表格位置");
        if (table.styleId) warnings.add("表格样式定义");
        for (const row of table.rows) {
          for (const cell of row.cells) {
            if (cell.textDirection) warnings.add("单元格竖排文字");
            check(cell.document);
          }
        }
      }
      for (const block of p.blocks) {
        if (block.math || block.mathXml) warnings.add("公式");
        if (block.enclosed || block.asianLayout) warnings.add("中文特殊排版");
        if ((block.field || block.link) && !blockField(block)) warnings.add("部分域或链接");
        const picture = block.drawing;
        if (!picture) continue;
        if (picture.embeddedPicture) warnings.add("嵌入对象");
        if (picture.shape?.text) warnings.add("文本框内容");
        if (picture.pictureAppearance && Object.keys(picture.pictureAppearance).length) warnings.add("图片裁剪或效果");
        if (picture.anchorSet?.polygon?.length) warnings.add("自定义环绕轮廓");
      }
    }
  }
  check(doc);
  for (const section of doc.sections) {
    for (const header of section.headers.values()) check(header);
    for (const footer of section.footers.values()) check(footer);
  }
  return [...warnings];
}
