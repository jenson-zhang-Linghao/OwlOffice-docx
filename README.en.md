# OwlOffice Word

[简体中文](README.md) · [Open the editor](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?lang=en) · [Product overview](https://jenson-zhang-linghao.github.io/OwlOffice-docx/en/about/) · [Live demos](#live-demos) · [MIT License](LICENSE)

OwlOffice Word is an open-source Word document editor that runs in the browser. It opens DOCX files and unencrypted Word 97–2003 DOC files, lays them out as pages, and saves edited documents as DOCX. Files are processed locally in the browser, including direct import of binary DOC files.

Switch between **English** and **简体中文** in the top bar while editing. The editor remembers your choice. Add `?lang=en` or `?lang=zh-CN` to a link to open the editor in a particular language.

## Live demos

The **Demos** menu opens each example in its own tab. These three demos include English document text. The menu also gives you access to the rest of the sample library.

| Demo | What to try |
| --- | --- |
| [Table of Contents and Outline](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?demo=toc&lang=en) | Click a contents entry or turn on the Navigation Pane under **View** to jump to a heading. |
| [Table Layout](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?demo=table&lang=en) | Compare cell alignment, margins, and row heights. Select a cell to display **Table Layout** tools. |
| [Comments and Track Changes](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?demo=review&lang=en) | Inspect comments and tracked changes. Use the **Review** tab to navigate, accept, or reject changes. |

## Features

| Area | What you can do |
| --- | --- |
| Open and save | Open a local DOCX or DOC, create a blank document, and download it as DOCX. |
| Pages and navigation | View, zoom, and print pages. Navigate using the outline, page thumbnails, or search results. Toggle rulers, gridlines, or Focus mode. |
| Text and paragraphs | Edit Chinese and English text, use an input method, find and replace, and undo or redo edits. Adjust fonts, spacing, alignment, styles, and multilevel lists. |
| Tables | Add rows and columns, merge or split cells, and adjust height, width, margins, and borders. View multipage tables with repeating header rows. |
| Pictures and text boxes | Insert, resize, crop, and position pictures. Edit text boxes, wrap text around objects, and manage their order in the Selection Pane. |
| Pages, headers, and footers | Insert covers, blank pages, and breaks. Edit section headers and footers, insert page numbers, and use different first, odd, or even pages. |
| References and review | Insert tables of contents, notes, citations, captions, and cross-references. Add comments and accept or reject tracked changes. |

You can insert and replace DIB, JFIF, ICO, and AVIF images. Some formats depend on browser support. When importing a legacy DOC, the editor adds a BMP header to packed DIB images. DOCX export can keep both the original SVG and its PNG fallback.

View, insert, and replace HEIC, HEIF, and JPEG 2000 pictures (JP2, J2K, J2C, JPC). The editor loads decoders on demand and generates PNG previews in browser workers. DOCX export preserves original image data. Multi-image HEIF files display their primary image. Previews are limited to 25 million pixels. JPEG 2000 files with subsampled components are not supported.

When embedding the editor, deploy the generated decoder chunks and `IMAGE-LICENSES.txt` together. HEIF uses [libheif-js](https://github.com/catdad-experiments/libheif-js) (LGPL-3.0) and requires WebAssembly. JPEG 2000 uses [jpeg2000](https://github.com/runk/jpeg2000) (Apache-2.0). A site's content security policy can restrict the Blob workers used by these decoders.

EMF, WMF, and EMF+ previews support common Chinese labels, lines, shapes, and rectangular clipping. EMF and EMF+ also support some Bézier curves and coordinate transforms. Text appearance depends on installed fonts. Glyph indices, complex clipping, or unsupported drawing commands can result in a bitmap preview or placeholder. DOCX export retains the original metafile.

You can view, insert, and replace `.tif` and `.tiff` pictures. The browser decodes them locally. For multipage TIFFs, the editor previews the first page and keeps the entire original file when saving to DOCX. Each preview is limited to 25 million pixels and 32,767 pixels per side.

Fidelity varies with the features used in the source document. Installed fonts can affect line breaks and pagination. See the [DOCX layout audit](docs/docx-layout-audit-web.md) for known compatibility details in Chinese.

## Screenshots

### English editor and document outline

![English toolbar with the Navigation Pane and a paginated table of contents](docs/screenshots/editor-en.png)

### Table layout

![Table layout tools and sample cells with different vertical alignments and margins](docs/screenshots/table-layout-en.png)

### Comments and tracked changes

![Review tools with tracked changes and a comment in the page margin](docs/screenshots/review-en.png)

## How it works

The TypeScript engine separates document content, page layout, and drawing. The reader imports data into a shared model and the layout engine measures and positions text, tables, and drawings before the Canvas 2D renderer paints each page.

```mermaid
flowchart LR
  DOCX[".docx"] --> DocxReader
  DOC[".doc"] --> DocReader
  DocxReader --> Model["Document model"]
  DocReader --> Model
  Input["Keyboard, pointer, and IME"] --> Model
  Model --> Stream["Text and object stream"]
  Stream --> Layout["Measurement, line breaking, and pagination"]
  Layout --> Canvas["Canvas 2D renderer"]
  Model --> Writer["DocxWriter"]
  Writer --> Output[".docx download"]
```

1. **Read**. [DocxReader](src/io/docx/reader/DocxReader.ts) parses OOXML parts and relationships. [DocReader](src/io/doc/DocReader.ts) reads the supported streams in legacy binary Word files.
2. **Lay out**. [Document](src/model/document/Document.ts) stores content, styles, lists, and sections. [WordStreamBuilder](src/model/flatten/WordStreamBuilder.ts) builds character and object streams. [StoryLayout](src/layout/StoryLayout.ts) measures text and applies line breaking, pagination, and floating object wrapping.
3. **Draw and edit**. [StoryPainter](src/render/story/StoryPainter.ts) draws the positioned content. [HitTester](src/selection/HitTester.ts) maps pointer coordinates to document positions. Editing commands update the model and lay out the affected content.
4. **Save**. [DocxWriter](src/io/docx/writer/DocxWriter.ts) serializes the current model into a DOCX file for download. The layout specifications are collected in [docs/specs](docs/specs/README.md).

## Getting started

### Embed in your website

`@owloffice/word` mounts the full editor, including the ribbon, Word table tools, pictures, references, review tools, and both interface languages.

Install the package from npm in your site project.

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
  locale: "en",
  topBar: { open: false },
  onError: (error) => console.error(error),
});

const picker = document.querySelector<HTMLInputElement>("#document-file")!;
picker.addEventListener("change", async () => {
  const file = picker.files?.[0];
  if (file) await editor.open(file).catch(console.error);
});
```

| API | Behavior |
| --- | --- |
| `open(file)` | Opens DOCX or an unencrypted Word 97–2003 DOC. The promise rejects if import fails. |
| `exportFile()` | Returns a DOCX `File` for download or upload. |
| `newDocument()` | Creates a blank document. |
| `setLocale(locale)` | Switches between `en` and `zh-CN`. |
| `setTopBar(options)` | Updates visibility for the specified top bar controls. |
| `destroy()` | Unmounts the editor and releases listeners and dialogs. |

Starting in `0.2.0`, `topBar` controls `undo`, `redo`, `new`, `open`, `save`, `print`, and `locale` individually. Set a control to `false` to hide it or `true` to show it. Controls are visible by default. Hide **Open** to use the host page’s file picker. Keyboard shortcuts and editor methods remain available. Zoom controls are on the status bar. The editor ignores the legacy `topBar.zoom` option.

Provide `onSave(file)` to handle saves from the toolbar or keyboard shortcut. By default the browser downloads the file. Use `onChange` to receive document changes, including open and new, `onLocaleChange` for language changes, and `onImportWarnings` for legacy DOC import warnings. The editor reports toolbar open and save errors through `onError`.

Give the container an explicit height. In React or Vue, create the editor after mounting and call `destroy()` on unmount. The current version supports one mounted instance per page.

### In the browser

1. Click **Open** to select a local `.docx` or `.doc` file, or choose **New**.
2. Use the top toolbar to edit. Double-click a header or footer to edit it. Select a table cell for table layout tools.
3. Click **Save** or press `Ctrl+S` / `Cmd+S` to download your DOCX.

### Local development

Use Node.js 20.19+ in the 20.x series or Node.js 22.12+ with npm. GitHub Actions uses Node.js 24.

```bash
git clone https://github.com/jenson-zhang-Linghao/OwlOffice-docx.git
cd OwlOffice-docx
npm ci
npm run dev
```

Open the local URL printed by Vite. Append `?lang=en&demo=toc` to open the English table of contents demo.

```bash
npm test
npm run test:watch
npm run build
```

## License

Source code is licensed under the [MIT License](LICENSE). Bundled fonts are distributed under their respective licenses.
