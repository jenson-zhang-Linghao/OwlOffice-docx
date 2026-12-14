# OwlOffice Word

[English](README.en.md)

OwlOffice Word 是一款在浏览器中运行的 Word 文档查看与编辑器。它按纸张页面呈现正文、表格、图片和页眉页脚，支持打开 `.docx` 和未加密的 Word 97–2003 `.doc`，编辑后保存为 `.docx`。

在顶部可切换 **简体中文** 或 **English**。编辑器会记住选择，链接可通过 `?lang=zh-CN` 或 `?lang=en` 指定界面语言。

[在线使用](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?lang=zh-CN) · [产品介绍](https://jenson-zhang-linghao.github.io/OwlOffice-docx/about/) · [在线演示](#在线演示) · [MIT 许可证](LICENSE)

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
| 打开与保存 | 打开本地 `.docx`、导入旧版 `.doc`、新建空白文档、保存为 `.docx`。文件在浏览器内解析和写回，旧版 `.doc` 导入无需第三方转换程序。 |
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
```

1. **读取**。[`DocxReader`](src/io/docx/reader/DocxReader.ts) 解开 OOXML 包，根据部件关系读取正文、样式、编号和媒体等内容。[`DocReader`](src/io/doc/DocReader.ts) 从复合二进制文件读取 Word 数据流，将支持的文本和格式映射到同一模型。
2. **建模与排版**。[`Document`](src/model/document/Document.ts) 保存段落、样式、编号和节。正文、页眉页脚、单元格和文本框可以各自排版。[`WordStreamBuilder`](src/model/flatten/WordStreamBuilder.ts) 把连续文字和行内对象转成字流。[`StoryLayout`](src/layout/StoryLayout.ts) 测量文字，根据页面约束计算断行、表格跨页、浮动对象绕排和页码。
3. **绘制与编辑**。[`StoryPainter`](src/render/story/StoryPainter.ts) 按计算出的坐标绘制内容。[`HitTester`](src/selection/HitTester.ts) 把鼠标位置映射到文档节点，用于光标和选区。键盘与中文输入法通过隐藏的 `textarea` 进入编辑命令，编辑更新模型，再重排受影响的内容。
4. **保存**。[`DocxWriter`](src/io/docx/writer/DocxWriter.ts) 把当前模型序列化为 `.docx`，由浏览器下载。项目采用的排版规范整理在 [docs/specs](docs/specs/README.md)。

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
| `exportFile()` | 返回可下载或上传的 `.docx` 类型 `File`。 |
| `newDocument()` | 新建空白文档。 |
| `setLocale(locale)` | 在 `zh-CN` 与 `en` 间切换界面。 |
| `setTopBar(options)` | 更新已挂载编辑器的顶部按钮显隐，只修改传入的项目。 |
| `destroy()` | 卸载界面，释放监听器和对话框。 |

`topBar` 从 `0.2.0` 起支持分别控制 `undo`、`redo`、`new`、`open`、`save`、`print` 和 `locale`。传入 `false` 隐藏，传入 `true` 显示，未配置的项目默认显示。例如，使用宿主的文件选择器时可隐藏编辑器中的「打开」。快捷键和编程接口仍可使用。缩放控件位于底部状态栏，旧配置 `topBar.zoom` 已不再生效。

`onSave(file)` 可以接管工具栏和快捷键保存，默认由浏览器下载。`onChange` 会在打开、新建或修改文档后触发，`onLocaleChange` 返回切换后的语言，`onImportWarnings` 接收旧版 DOC 的导入提示。`onError` 接收工具栏打开或保存失败的错误。

挂载容器需要明确的高度。React 或 Vue 应在 DOM 挂载后创建编辑器，并在组件卸载时调用 `destroy()`。当前每个页面可同时挂载一个实例。

### 在线使用

1. 点击 **打开**，选择本地 `.docx` 或 `.doc`，也可以点击 **新建**。
2. 用顶部工具栏编辑内容。双击页眉或页脚可编辑对应区域，点击表格单元格可进入表格布局工具。
3. 点击 **保存** 或按 `Ctrl+S` / `Cmd+S`，下载 `.docx`。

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
