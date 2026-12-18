# OwlOffice Word

[English](README.en.md)

OwlOffice Word 是一款在浏览器中运行的 Word 文档查看与编辑器。它按纸张页面呈现正文、表格、图片和页眉页脚，支持打开 `.docx` 和未加密的 Word 97–2003 `.doc`，默认按打开时的格式保存，新建文档默认使用 `.docx`。

在顶部可切换 **简体中文** 或 **English**。编辑器会记住选择，链接可通过 `?lang=zh-CN` 或 `?lang=en` 指定界面语言。

[在线使用](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?lang=zh-CN) · [产品介绍](https://jenson-zhang-linghao.github.io/OwlOffice-docx/about/) · [在线演示](#在线演示) · [MIT 许可证](LICENSE)

## 0.7.0 长表编辑

**浮动表格。** 在正文表格中打开「表格布局 → 更多 → 表格属性」，将「文字环绕」设为「四周型」，设置表格对齐和左右间距。表格较宽时可先缩小表格宽度，给正文留出空间。选择「嵌入型」可恢复随正文排列。嵌套表格不提供此切换。

**跨页合并与拆分。** 选择矩形区域后合并单元格，正文按阅读顺序保留。拆分时文字保留在左上格，其他新格为空。固定行高可能裁切超出高度的文字，需要显示全部文字时请选择自动或最小值。

**在续页编辑重复标题行。** 在任意一页点选或拖选表头文字，修改会同步到其他页。表头内用 Tab 或 Shift+Tab 切换单元格。重复显示的表头共用一份内容，保存时不会增加行数。

**控制表格跨页。** 单击单元格或选择多行，打开「表格布局 → 更多 → 表格属性 → 跨页断行」，选择「允许断行」或「保持整行」后点击「应用」。选区包含不同设置时显示「混合设置」。纵向合并单元格影响它覆盖的所有行。超过整页可用高度的行仍需跨页显示。

**按节设置页面。** 把光标放在要修改的节中，在「布局」里选择纸张大小、纸张方向或页边距。可用厘米设置自定义尺寸、装订线和页眉页脚距离。预览后选择当前节或整篇文档，再确认应用。只调整整篇页边距时，各节保留原来的纸张和方向。一次撤销即可恢复所有受影响的节。

**分栏排版。** 在「布局 → 分栏」中选择等宽分栏、左窄右宽、左宽右窄或自定义双栏。输入左栏宽度和栏间距后，右栏自动填满剩余空间。设置可应用到当前节或整篇文档，版心宽度不同时保持栏宽比例和栏间距。将光标放在多栏正文中，点「分栏符」让后面的文字从下一栏开始。选择「单栏」可恢复单栏排版。普通正文末页自动均衡，手动换栏、表格和浮动对象可能影响均衡效果。

**同页切换分栏。** 要让标题占整行、正文分两栏，请把光标放在标题下一段，点「布局 → 连续分节」，再将「分栏」设为双栏并应用到当前节。分节符插在当前段落之前。纸型、版心不兼容或剩余空间不足时，新节会换页。

**文档网格。** 在「布局 → 文档网格」选择只指定行网格、行和字符网格、字符对齐网格或无网格。行跨度和字符间距增量以磅为单位。打印按各页纸张尺寸生成，请在预览中核对混合方向，关闭额外缩放。

**打开 DOC 后，默认保存会返回 DOC。** 新增另存为、浏览模式和 DOC 保存风险提示。只接受 DOCX 的网站可设置 `defaultSaveFormat: "docx"`，详见下方升级说明。

**可选写回原文件。** 在支持文件写入的浏览器中，通过「打开」选择本机 DOC 或 DOCX。修改后点「保存」右侧箭头 →「写回原文件…」，确认覆盖并按浏览器提示授权。写回前请备份，复杂内容可能简化。检测到外部修改或已知内容损失风险时会阻止覆盖。新建、示例、恢复副本及不支持的浏览器继续下载副本。普通保存和 Ctrl / ⌘ + S 始终下载副本。

**本地草稿默认关闭。** 点击网页版底部的「本地草稿」可开启。暂停编辑约 2 秒后，浏览器会在本机保存最近一次修改的副本。刷新后可按名称和时间恢复。关闭开关会保留已有副本，选择「关闭并清除全部草稿」可删除。草稿可能简化复杂内容，无法保证找回退出前的最后几次输入。请保留原件并另行下载正式文件。

网页版在顶部显示默认保存格式，底部显示未保存和下载状态。新建或切换文档前可先下载副本。若检测到 DOC 重建风险，下载前可取消或改选 DOCX。浏览器发起下载后，请确认文件已保存到本机。

此候选版修复了 DOC 列表的缩进继承，并改善了中文两端对齐段落末尾单字另起一行的问题。

本地试用可在仓库根目录运行 `npm pack`，再在宿主项目中运行 `npm install /path/to/owloffice-word-0.7.0.tgz`。下方不带版本号的安装命令跟随 npm 的稳定版本。

## 在线演示

在 GitHub Pages 打开编辑器后，点击顶部的 **示例**，可从 16 份内置文档中选择。每份示例都在新标签页打开，原标签页里的文档可以继续编辑。

| 示例 | 可以体验 |
| --- | --- |
| [目录与大纲](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?lang=zh-CN&demo=toc) | 点击目录项跳到对应标题，也可从 **视图 → 大纲** 打开导航窗格。 |
| [表格版式](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?lang=zh-CN&demo=table) | 对照单元格的对齐、边距与行高，选中单元格后可使用表格布局工具。 |
| [批注与修订](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?lang=zh-CN&demo=review) | 查看页边批注和正文修订标记，用 **审阅** 工具在标记之间跳转。 |
| [页眉、页脚与分节](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?lang=zh-CN&demo=header) | 查看首页、奇偶页和分节页码，双击页眉或页脚进入编辑。 |

## 产品功能

| 功能 | 可以做什么 |
| --- | --- |
| 打开与保存 | 打开和保存本地 `.docx`、`.doc`，新建空白文档，另存为两种格式。解析和写入均在浏览器内完成，无需外部转换程序。 |
| 分页与导航 | 逐页预览、缩放和打印。通过标题大纲、页面和搜索结果跳转，按需显示标尺或切换专注模式。 |
| 文字与段落 | 支持中文输入法、剪切复制粘贴、查找替换和撤销重做。可编辑字体、字号、段落对齐、缩进、行距、样式及多级编号。 |
| 表格 | 插入表格和行列、合并与拆分单元格、拖动列宽、调整行高和边框。预览支持跨页排版和重复标题行。 |
| 图片与文本框 | 插入图片，调整尺寸、裁剪、位置和文字环绕。可编辑文本框，使用选择窗格管理对象和层级。 |
| 页面与页眉页脚 | 插入封面、空白页和分页符。双击进入页眉或页脚，可插入页码、设置首页及奇偶页不同、切换与上一节的链接。 |
| 引用与审阅 | 插入或更新目录，添加脚注、尾注、题注、引文和交叉引用。可添加与删除批注、跟踪修订，并接受或拒绝修订。 |

图片工具支持插入和替换 DIB、JFIF、ICO 和 AVIF，部分格式的显示取决于浏览器。导入旧版 DOC 时，编辑器会为 DIB 位图补齐 BMP 文件头。保存 DOCX 时可同时保留 SVG 原图和 PNG 兼容预览。

支持查看、插入和替换 HEIC、HEIF 和 JPEG 2000（JP2、J2K、J2C、JPC）图片。编辑器按需加载解码器，在浏览器的 Web Worker 中生成 PNG 预览，保存 DOCX 时保留原始图片数据。HEIF 多图文件只显示主图。单张预览上限为 2,500 万像素，部分带色度子采样的 JPEG 2000 图片暂不支持。

嵌入网站时，请一并部署构建生成的解码模块和 `IMAGE-LICENSES.txt`。HEIF 使用 [libheif-js](https://github.com/catdad-experiments/libheif-js)（LGPL-3.0），需要 WebAssembly。JPEG 2000 使用 [jpeg2000](https://github.com/runk/jpeg2000)（Apache-2.0）。解码器使用 Blob Worker，网站的内容安全策略可能会限制加载。

EMF、WMF 和 EMF+ 预览支持常见中文标注、线条、图形和矩形裁剪。EMF 和 EMF+ 还支持部分贝塞尔曲线和坐标变换。实际字形取决于本机字体。使用字形索引、复杂裁剪或未支持的绘图指令时，可能只显示内嵌位图或占位框。保存 DOCX 时保留原始图元文件。

可以在文档中查看、插入和替换 `.tif` 或 `.tiff` 图片。浏览器在本地解码，多页 TIFF 只预览第一页，保存 DOCX 时保留完整原图。单张预览上限为 2,500 万像素，宽和高各不超过 32,767 像素。

**DOC 保存范围**　打开后未经编辑的 DOC 直接返回原始文件内容，包含未解析的对象和宏。编辑后，写入器会用已导入的内容重新生成 Word 97–2003 格式的二进制文件，支持常用文字和段落格式、编号、表格、分节、页眉页脚、页码、外部链接和部分图片。正文和页眉页脚中的独立浮动图片可保留锚点、尺寸、文字环绕方式、环绕间距和相对层次。组合图形、自定义环绕轮廓、复杂样式或域可能简化，未导入的内容和宏不会写回。请保留原件。遇到模型中存在的公式或无法写入的绘图时，DOC 导出会报错，可改存 DOCX。

**DOC 文档属性与版式**　编辑后保存 DOC 时，保留原文件中通过结构检查的摘要和文档摘要属性流（包括自定义属性）。原作者、时间、缩略图及统计信息可能仍反映旧版本，分享前请检查。支持读写分栏参数、装订线、对称页边距、字符网格间距、内嵌图片的旋转和翻转，以及独立浮动直线、矩形、椭圆、箭头等常用形状。可读取已有多栏的独立宽度和间距，界面支持自定义双栏。复杂表格、浮动图文绕排或断行反复变化时，可能按较窄栏宽排版。复杂混排的字符位置和跨页断点可能与桌面 Word 有差异。带文字的形状、组合对象和特殊线条效果可能丢失或简化。

**DOC 表格**　可保留单元格纯色底纹、彩色边框、对角线和各边的内边距。边距按单元格、行、表格的顺序取值。分页时支持重复表头和禁止行跨页，页底放不下首行正文时会将表头一同移到下一页。复杂图案底纹和部分特殊线型会简化，分页位置可能与 Word 略有差异。

**DOC 样式与制表位**　保存时可保留段落样式、字符样式、样式继承关系和单独设置的文字格式。支持左对齐、居中、右对齐和小数点对齐制表位，以及目录点线等引导符。支持在子样式或段落中清除继承的制表位。暂不保留竖线制表位、列表专用制表位及完整的表格样式定义。

**DOC 目录与交叉引用**　支持读写多级目录、目录页码、文档内链接、正文段落书签、文字和页码引用（REF、PAGEREF）、样式引用（STYLEREF）和题注编号（SEQ）。网页显示当前排版的页码。打开 DOC 后，普通保存或另存为 DOCX 会保留文件中已有的目录页码，避免网页与 Word 的分页差异改写目录。增删内容导致分页变化时，使用“引用 → 更新目录”按当前大纲和网页分页重新生成条目，或在桌面 Word 中更新目录。按章编号的题注优先显示文件中保存的编号。选定部分文字或跨段的书签会简化为起始段落，未支持的复杂域可能只保留显示文字。

**DOC 修订**　可在“审阅”中跟踪文字的插入和删除。保存并重新打开 DOC 后，仍可逐条接受或拒绝修订。关闭修订只会停止记录后续编辑，已有修订会保留作者和时间（UTC，精确到分钟）。暂不保留格式变更、段落标记或表格结构的修订历史。

**DOC 批注与注释**　支持正文及表格中的位置批注、跨段落批注和自动编号的脚注、尾注。批注保留作者、缩写、选中范围和多行文字。时间按 UTC 写入，精确到分钟。脚注和尾注按正文引用顺序重新编号。注释内容按纯文本保存，暂不保留批注回复层级、富文本和自定义脚注符号。

复杂版式、特殊对象和旧版 `.doc` 的保留程度取决于文档使用的特性。浏览器可用字体也会影响换行和分页。排版兼容范围可参考[网页版 DOCX 排版审计](docs/docx-layout-audit-web.md)。

## 产品截图

以下截图均来自浏览器中运行的编辑器，使用仓库自带的示例文档。

### 文档预览与大纲导航

![主编辑器界面，左侧为标题导航，右侧为带页码的目录页面](docs/screenshots/editor.png)

### 表格布局

![选中表格单元格后显示表格布局工具栏，页面展示单元格对齐、边距和行高](docs/screenshots/table-layout.png)

### 批注与修订

![审阅工具栏、正文修订标记和页边批注](docs/screenshots/review.png)

## 工作原理

项目源自作者此前编写的 JavaScript Word 引擎，现用 TypeScript 实现。文档内容、排版结果和画布绘制各有独立的数据结构。排版引擎先计算文字、表格与图片的位置，再通过 Canvas 2D 绘制页面。

```mermaid
flowchart LR
  DOCX[".docx"] --> DocxReader
  DOC[".doc"] --> DocReader
  DocxReader --> Model["Document 模型"]
  DocReader --> Model
  Input["键盘、鼠标与输入法"] --> Model
  Model --> Stream["字符与对象字流"]
  Stream --> Layout["测宽、断行与分页"]
  Layout --> Canvas["Canvas 2D 绘制"]
  Model --> Writer["DocxWriter"]
  Writer --> Output[".docx 下载"]
  Model --> DocWriter --> Binary[".doc 下载"]
```

1. **读取**。[`DocxReader`](src/io/docx/reader/DocxReader.ts) 解开 OOXML 包，根据部件关系读取正文、样式、编号和媒体等内容。[`DocReader`](src/io/doc/DocReader.ts) 从复合二进制文件读取 Word 数据流，将支持的文本和格式映射到同一模型。
2. **建模与排版**。[`Document`](src/model/document/Document.ts) 保存段落、样式、编号和节。正文、页眉页脚、单元格和文本框可以各自排版。[`WordStreamBuilder`](src/model/flatten/WordStreamBuilder.ts) 把连续文字和行内对象转成字流。[`StoryLayout`](src/layout/StoryLayout.ts) 测量文字，根据页面约束计算断行、表格跨页、浮动对象绕排和页码。
3. **绘制与编辑**。[`StoryPainter`](src/render/story/StoryPainter.ts) 按计算出的坐标绘制内容。[`HitTester`](src/selection/HitTester.ts) 把鼠标位置映射到文档节点，用于光标和选区。键盘与中文输入法通过隐藏的 `textarea` 进入编辑命令，编辑更新模型，再重排受影响的内容。
4. **保存**。[`DocxWriter`](src/io/docx/writer/DocxWriter.ts) 生成 `.docx`，[`DocWriter`](src/io/doc/DocWriter.ts) 将文本、格式和图片写入 OLE 复合文件，生成 `.doc`。项目采用的排版规范整理在 [docs/specs](docs/specs/README.md)。

## 快速开始

### 嵌入自己的网站

`@owloffice/word` 提供可挂载的完整编辑器。工具栏、Word 表格编辑、图片、目录、审阅和中英文切换都可在宿主页面内使用。

在宿主项目中通过 npm 安装。

```bash
npm install @owloffice/word
```

```html
<input id="document-file" type="file" accept=".doc,.docx" />
<div id="word-editor" style="height: 680px"></div>
```

```ts
import { createWordEditor } from "@owloffice/word";
import "@owloffice/word/style.css";

const editor = createWordEditor(document.querySelector<HTMLElement>("#word-editor")!, {
  locale: "zh-CN",
  topBar: { open: false },
  onError: (error) => console.error(error),
});

const picker = document.querySelector<HTMLInputElement>("#document-file")!;
picker.addEventListener("change", async () => {
  const file = picker.files?.[0];
  if (file) await editor.open(file).catch(console.error);
});
```

| 接口 | 用途 |
| --- | --- |
| `open(file)` | 在当前编辑器打开 `.docx` 或未加密的 Word 97–2003 `.doc`。读取失败时返回拒绝的 Promise。 |
| `exportFile()` | 默认返回与打开时格式一致的 `File`。新建文档使用 DOCX。可通过 `defaultSaveFormat` 覆盖默认值。 |
| `exportFile("doc")` / `exportFile("docx")` | 指定导出副本的格式，不改变默认保存格式。 |
| `newDocument()` | 新建空白文档。 |
| `setLocale(locale)` | 在 `zh-CN` 与 `en` 间切换界面。 |
| `setReadOnly(active)` | 传入 `true` 锁定浏览模式，传入 `false` 恢复编辑。 |
| `isReadOnly()` | 返回当前是否在浏览模式中。 |
| `setTopBar(options)` | 更新已挂载编辑器的顶部按钮显隐，只修改传入的项目。 |
| `destroy()` | 卸载界面，释放监听器和对话框。 |

**浏览模式**可从「视图 → 浏览模式」进入，点击「返回编辑」或按 Esc 退出。支持翻页、查找、复制、缩放和打印。独立网页可在地址中加入 `?mode=view`，已有参数时使用 `&mode=view`。

嵌入网站时，可用 `createWordEditor(container, { readOnly: true })` 将界面锁定为只读。用户无法自行切回编辑，宿主可调用 `editor.setReadOnly(false)` 解锁。此设置只控制编辑操作，宿主仍可调用 `open()` 和 `exportFile()`。如需限制文件访问，请在服务端设置权限。

`topBar` 支持分别控制 `undo`、`redo`、`new`、`open`、`save`、`saveAs`、`print` 和 `locale`。传入 `false` 隐藏，传入 `true` 显示，未配置的项目默认显示，`0.5.0` 新增的 `saveAs` 未指定时跟随 `save`。例如，使用宿主的文件选择器时可隐藏编辑器中的「打开」。快捷键和编程接口仍可使用。缩放控件位于底部状态栏，旧配置 `topBar.zoom` 已不再生效。

保存 DOC 前，宿主可以调用 `editor.getDocSaveWarnings()` 获取当前语言的已知风险列表。重建 DOC 成功且发现风险时，工具栏保存和 `exportFile("doc")` 都会触发 `onExportWarnings(warnings)`。提示不会取消保存。未经编辑的 DOC 直接返回原件，不触发该回调。空列表不保证完全无损。

`onSave(file)` 可以接管工具栏和快捷键保存，默认由浏览器下载。打开 DOC 后，默认保存会返回 `application/msword`。请按返回的文件名和类型存储。`onChange` 会在打开、新建或修改文档后触发，`onLocaleChange` 返回切换后的语言，`onImportWarnings` 接收旧版 DOC 的导入提示。`onError` 接收工具栏打开或保存失败的错误。

挂载容器需要明确的高度。React 或 Vue 应在 DOM 挂载后创建编辑器，并在组件卸载时调用 `destroy()`。当前每个页面可同时挂载一个实例。

### 从 0.4.x 升级到 0.5.0

0.5.0 默认按文件实际格式保存。仅接收 DOCX 的网站可在创建编辑器时指定默认格式，并隐藏「另存为」。工具栏保存、快捷键和无参数的 `exportFile()` 都会直接生成 DOCX。显式调用 `exportFile("doc")` 仍会导出 DOC 副本。

```ts
const editor = createWordEditor(container, {
  defaultSaveFormat: "docx",
  topBar: { saveAs: false },
  onSave: async file => { await uploadDocx(file); },
});
```

打开 DOC 后，如果撤销全部编辑且修订开关与打开时相同，导出 DOC 仍会返回原始字节，包括宏等未解析的内容。若要保存修改，建议保留原件并检查风险提示。

### 在线使用

1. 点击 **打开**，选择本地 `.docx` 或 `.doc`，也可以点击 **新建**。
2. 用顶部工具栏编辑内容。双击页眉或页脚可编辑对应区域，点击表格单元格可进入表格布局工具。
3. 点击 **保存** 或按 `Ctrl+S` / `Cmd+S`，按原格式下载。点击**保存**旁的下拉箭头可另存为 DOC 或 DOCX。

### 本地运行

需要 Node.js 20.19 或更新的 20.x 版本，或 Node.js 22.12 及以上版本，以及 npm。GitHub Actions 使用 Node.js 24。

```bash
git clone https://github.com/jenson-zhang-Linghao/OwlOffice-docx.git
cd OwlOffice-docx
npm ci
npm run dev
```

打开终端输出的本地地址。默认端口是 `5173`，被占用时 Vite 会尝试下一个端口。本地地址后添加 `?demo=toc`、`?demo=table` 或 `?demo=review` 可直接打开对应示例。

```bash
npm test            # 运行测试
npm run test:watch  # 持续运行测试
npm run build       # 类型检查并输出到 dist/
```

## 开源许可证

项目代码采用 [MIT License](LICENSE)。随附字体按其各自的许可声明分发。
