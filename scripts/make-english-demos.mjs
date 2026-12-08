import { readFile, writeFile } from "node:fs/promises";
import JSZip from "jszip";

const demos = {
  toc: {
    "目录": "Table of Contents",
    "第一章 总则": "1. Project Overview",
    "第一节 目的": "Purpose",
    "第二节 范围": "Scope",
    "第二章 管理要求": "2. Project Management",
    "第一节 职责": "Responsibilities",
    "第三章 附则": "3. Implementation",
    "第一节 生效": "Effective Date",
    "本章说明编制目的和适用范围。目录里这一条的页码应为 2。": "This chapter describes the purpose and scope of the project.",
    "统一文档结构，方便按标题查阅。": "Use a consistent structure so readers can navigate by heading.",
    "适用于正文里带大纲级别的标题。": "The table of contents includes headings with an outline level.",
    "本章从第 3 页开始。点击目录中的蓝色标题，会跳到这里。": "Follow the link from the table of contents to jump to this heading.",
    "目录按大纲级别收集标题，排版完成后填写右侧页码。": "Page numbers in the table of contents follow the document layout.",
    "本章在第 4 页。二级标题比一级标题多缩进一截。": "Second-level headings are indented in the table of contents.",
    "自发布之日起生效。": "This policy takes effect on publication.",
  },
  table: {
    "表格版式": "Table Layout",
    "下面每节对应一种表格特性。框的颜色只是为了把格子衬出来。": "Each section demonstrates a table layout feature. Select a cell to explore the layout tools.",
    "1. 垂直对齐": "1. Vertical alignment",
    "三格行高相同。字分别贴在上沿、正中和下沿。": "The cells share a row height and use different vertical alignments.",
    "顶对齐": "Top",
    "居中": "Center",
    "底对齐": "Bottom",
    "2. 单元格边距": "2. Cell margins",
    "左格文字贴着框线。右格上下左右都留出一截空隙。": "Compare the cell with no margins to the cell with space on all four sides.",
    "贴着边框": "No margins",
    "四周留出空隙": "Margins on all sides",
    "3. 行高": "3. Row height",
    "第一行是固定高度，第二行是最小值，第三行跟着文字。": "Compare exact, minimum, and automatic row heights.",
    "固定行高，多出来的空白留在字下面。": "Exact height",
    "至少这么高。字少的时候行也不会更矮。": "Minimum height",
    "这一行跟着字走。": "Automatic height",
    "4. 表宽和对齐": "4. Table width and alignment",
    "三张表都是半行宽。第一张靠左并再缩进一点，第二张居中，第三张靠右。最后一张拉满整行。": "The first three tables are half-width. The last table fills the text area.",
    "靠左，并缩进": "Left with an indent",
    "靠右": "Right",
    "整行宽": "Full width",
    "5. 表格线": "5. Table borders",
    "每张表只改线。外框、内部、横线、竖线、虚线、点线、斜线、粗细，以及某一格自己的框。": "The tables vary border placement, line style, and line weight.",
    "外框粗，里面细": "Thick outside borders, thin inside borders",
    "只留外框": "Outside borders only",
    "只留内部的线": "Inside borders only",
    "只留横线": "Horizontal borders only",
    "只留竖线": "Vertical borders only",
    "外框虚线，内部点线": "Dashed outside borders, dotted inside borders",
    "0.5 磅、1.5 磅、3 磅": "0.5, 1.5, and 3 pt borders",
    "0.5 磅": "0.5 pt", "1.5 磅": "1.5 pt", "3 磅": "3 pt",
    "细": "Thin", "中": "Medium", "粗": "Thick",
    "斜线，以及单独一格的红框": "Diagonal borders and a single cell with red borders",
    "斜线格": "Diagonal lines",
    "这一格四边描红": "Red borders",
    "旁边仍是细线": "Thin borders",
    "不要线，只留底色": "Shading without borders",
    "6. 表中表": "6. Nested tables",
    "外层右边那一格里面又是一张两行两列的表，甲乙丙丁各占一格。": "The right cell contains a two-by-two table.",
    "外层这一格只有文字。右边整格是另一张表。": "This cell contains text. The cell on the right contains a table.",
    "7. 格子里的图": "7. Pictures in cells",
    "图片嵌在左格里，左格因此变高。右格文字在这一行里垂直居中。": "The picture sets the row height. The text on the right is vertically centered.",
    "图下面还有一行字。": "Text below the picture.",
    "右边这格和图片同一行，行高跟着图片走。": "This cell shares the row with the picture.",
    "8. 标题行跨页": "8. Repeating header rows",
    "这一页放不下整张表。下一页开头仍是橙色标题行，再接后面的数据。": "The orange header row repeats on the next page.",
    "标题行，翻到下一页还会再出现": "This header repeats on the next page.",
    "甲": "A", "乙": "B", "丙": "C", "丁": "D", "戊": "E", "己": "F", "庚": "G", "辛": "H", "壬": "I",
  },
  review: {
    "审阅示例": "Review Demo",
    "蓝色下划线是插入，红色删除线是删除。黄底是批注，页底是脚注。": "Blue underlining shows insertions and red strikethrough shows deletions. Comments are highlighted, and footnotes appear at the bottom of the page.",
    "这份说明": "This draft ",
    "补充了最新口径": "uses the latest figures",
    "，原来的": " in place of the ",
    "旧说法": "earlier estimate",
    "不再使用。": ".",
    "请看": "Please verify ",
    "这段需要核对的数字": "the figures in this section",
    "，出处见脚注": " against the source",
    "。": ".",
    "选中修订文字后，可以用上方的「接受」或「拒绝」。批注和脚注菜单里可以跳到对应位置。": "Select a change and choose Accept Change or Reject Change on the Review tab. Use Comments or Footnotes to navigate.",
    "选中修订后可以用「接受」或「拒绝」。批注和脚注菜单可以跳到对应位置。": "Select a change and choose Accept Change or Reject Change on the Review tab. Use Comments or Footnotes to navigate.",
    "这里的数字要和年报第 12 页核对。": "Check these figures against page 12 of the annual report.",
    "数据来自 2024 年年报。": "Source: 2024 annual report.",
    "张三": "Alex Lee",
    "张": "AL",
  },
};

function escapeXml(text) {
  return text.replace(/[&<>"]/g, (character) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[character]);
}

for (const [id, labels] of Object.entries(demos)) {
  const source = new URL(`../public/${id}-demo.docx`, import.meta.url);
  const zip = await JSZip.loadAsync(await readFile(source));
  const parts = ["word/document.xml", "word/comments.xml", "word/footnotes.xml", "docProps/core.xml"];
  const translated = (text) => {
    if (Object.hasOwn(labels, text)) return escapeXml(labels[text]);
    const row = /^第 (\d+) 行$/.exec(text);
    if (id === "table" && row) return `Row ${row[1]}`;
    return text;
  };
  for (const part of parts) {
    const entry = zip.file(part);
    if (!entry) continue;
    const xml = await entry.async("string");
    const english = xml.replace(/>([^<>]+)</g, (_, value) => `>${translated(value)}<`)
      .replace(/(w:(?:author|initials)=")([^"]+)"/g, (_, prefix, value) => `${prefix}${translated(value)}"`);
    zip.file(part, english);
  }
  await writeFile(new URL(`../public/${id}-demo-en.docx`, import.meta.url),
    await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}
