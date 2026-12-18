# OwlOffice Word

[简体中文](README.md) · [Open the editor](https://jenson-zhang-linghao.github.io/OwlOffice-docx/?lang=en) · [Product overview](https://jenson-zhang-linghao.github.io/OwlOffice-docx/en/about/) · [Live demos](#live-demos) · [MIT License](LICENSE)

OwlOffice Word is an open-source Word document editor that runs in the browser. It opens DOCX files and unencrypted Word 97–2003 DOC files, lays them out as pages, and saves in the original format by default. Files are processed locally in the browser, including direct import of binary DOC files.

Switch between **English** and **简体中文** in the top bar while editing. The editor remembers your choice. Add `?lang=en` or `?lang=zh-CN` to a link to open the editor in a particular language.

## 0.7.0 Multipage tables

**Floating tables.** Open Table Layout → More → Table Properties in a body table. Choose Square under Text Wrapping, then set alignment and side spacing. Reduce the width if text needs more room. Choose In Line with Text to restore inline placement. This switch is unavailable for nested tables.

**Merge and split.** Merge a rectangular selection across pages to keep text in reading order. Splitting keeps the text in the upper-left cell and leaves the new cells empty. Exact heights can clip text. Choose automatic or minimum height to fit the contents.

**Edit repeated table headers.** Click or select header text on a later page to edit it across all pages. Use Tab and Shift+Tab to move between header cells. Saving preserves a single set of header rows.

**Control page breaks in tables.** Click a cell or select several rows. Open Table Layout → More → Table Properties → Row break, choose Allow splitting or Keep together, then click Apply. Mixed selections retain individual settings until you choose a value. A vertically merged cell affects all rows it spans. Rows taller than a full page still split.

**Set up pages by section.** Place the cursor in a section and open Layout to change paper size, orientation or margins. Enter custom dimensions, gutter and header or footer distances in centimeters. Preview the page and apply the changes to the current section or the whole document. Changing only margins preserves each section’s paper size and orientation. Undo restores all affected sections in one step.

**Columns.** Open Layout → Columns to choose equal widths, a narrow left or right column, or custom two-column widths. Enter the left width and spacing to calculate the right width. Applying settings across sections preserves the proportions and the gap. Place the cursor in multi-column body text and choose Column Break to move the following text to the next column. Choose One column to return to a single column. Ordinary text balances on the final page. Manual breaks, tables and floating objects can affect balancing.

**Change columns on the same page.** To keep a full-width heading above two columns, place the cursor in the following paragraph. Choose Layout → Continuous Break, then apply two columns to the current section. The break goes before the paragraph. Incompatible page geometry or insufficient space can start a new page.

**Document grid.** Open Layout → Document Grid to select lines, lines and characters, character snapping or no grid. Enter line pitch and the character spacing adjustment in points. When printing, check mixed orientations in the preview and disable additional scaling.

**After opening a DOC file, Save now returns DOC by default.** This release adds Save As, viewing mode and DOC export warnings. Hosts accepting only DOCX can set `defaultSaveFormat: "docx"`. See the upgrade guide below.

**Optional in-place updates.** In a supported browser, use Open to select a local DOC or DOCX. After editing, open the arrow next to Save, choose “Write to original file…” and confirm replacement and browser permissions. Back up the original first. Complex content may be simplified. Detected external changes and known loss risks block replacement. New documents, demos, recovered drafts and unsupported browsers use downloads. Save and Ctrl / ⌘ + S still download copies.

**Local drafts are off by default.** Enable them in the web status bar. After about two seconds of inactivity, the browser stores a local copy. Reopen the drafts panel to recover a copy by name and time. Turning off autosave retains existing drafts. Use “Turn off and clear all drafts” to delete them. Drafts may simplify complex content or miss your last edits. Keep your original and download your work separately.

The web editor shows the default format and unsaved changes. You can download a copy before switching documents. When DOC export risks are detected, you can cancel or choose DOCX. Check your downloads to confirm the file was saved.

This candidate fixes list indentation in binary DOC files and reduces single-character lines at the end of justified Chinese paragraphs.

To try this build locally, run `npm pack` at the repository root, then run `npm install /path/to/owloffice-word-0.7.0.tgz` in the host project. The unversioned install command below follows the stable npm release.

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
| Open and save | Open a local DOCX or DOC, create a blank document, and save in the source format or choose DOCX or DOC. New files default to DOCX. |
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

**DOC export** preserves the original bytes of an unedited DOC, including unparsed objects and macros. After editing, the browser builds a new Word 97–2003 binary file from imported content. It supports common text and paragraph formatting, lists, tables, sections, headers, footers, page numbers, external links and selected image formats. Standalone floating pictures in the body, headers and footers retain their anchors, size, text wrapping, wrap distances and relative stacking order. Grouped shapes, custom wrap contours, complex styles and fields may be simplified. Macros and content missing from the imported model are lost. Keep the original. If the model contains equations or unsupported drawings, DOC export rejects the request. Use DOCX for those features.

**DOC properties and layout** retain the original summary and document summary streams, including custom properties, when they pass structural checks. Review metadata before sharing. Authors, timestamps, thumbnails and statistics may reflect an earlier version. DOC supports column settings, gutters, mirrored margins, character grid spacing, inline picture rotation and flips, and standalone floating lines, rectangles, ellipses and arrow shapes. The web editor reads individual column widths and gaps and lets you customize two columns. Complex tables, text wrapping around floating objects and unstable line breaks can use the narrower width. Complex mixed scripts and page breaks can differ from desktop Word. Shapes with text, groups and advanced line effects may be omitted or simplified.

**DOC tables** retain solid cell fills, RGB borders, diagonals and padding on each side. Cell padding overrides row and table defaults. The editor repeats headers on subsequent pages, honors the option to keep rows together and moves headers to the next page when the first body line cannot fit. Complex fill patterns and some border styles are simplified. Page breaks may differ from Word.

**DOC styles and tab stops** retain paragraph and character styles, their inheritance and local formatting overrides. Left, center, right and decimal tab stops support leaders such as the dots before page numbers in a table of contents. Derived styles and paragraphs can clear inherited stops. Bar tabs, list-specific tabs and full table style definitions are not preserved.

**DOC tables of contents and cross-references** support multiple levels, page numbers, internal links, body paragraph bookmarks, REF, PAGEREF, STYLEREF and SEQ fields. The browser displays page numbers for its own layout. When you open a DOC, saving or exporting to DOCX keeps the original table of contents page numbers. If edits change pagination, use **References → Update Table of Contents** to rebuild entries using the current outline and browser layout, or update the table of contents in desktop Word. Chapter-based captions use the saved numbers when available. Bookmarks covering part of a paragraph or multiple paragraphs are mapped to their starting paragraph. Unsupported fields may retain only their display text.

**DOC tracked changes** let you record text insertions and deletions in the **Review** tab, then accept or reject them after saving and reopening the file. Turning off tracking stops recording new edits. Existing changes retain their authors and timestamps (UTC, rounded down to the minute). Revision history for formatting, paragraph marks and table structure is not preserved.

**DOC comments and notes** can be anchored in the body and in tables. Both point comments and ranges spanning paragraphs retain the author, initials and multiline text. Dates use UTC with minute precision. Automatic footnotes and endnotes are renumbered in reference order. Comments and notes use plain text. Reply threads, rich formatting and custom note symbols are not preserved.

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
  Model --> DocWriter --> Binary[".doc download"]
```

1. **Read**. [DocxReader](src/io/docx/reader/DocxReader.ts) parses OOXML parts and relationships. [DocReader](src/io/doc/DocReader.ts) reads the supported streams in legacy binary Word files.
2. **Lay out**. [Document](src/model/document/Document.ts) stores content, styles, lists, and sections. [WordStreamBuilder](src/model/flatten/WordStreamBuilder.ts) builds character and object streams. [StoryLayout](src/layout/StoryLayout.ts) measures text and applies line breaking, pagination, and floating object wrapping.
3. **Draw and edit**. [StoryPainter](src/render/story/StoryPainter.ts) draws the positioned content. [HitTester](src/selection/HitTester.ts) maps pointer coordinates to document positions. Editing commands update the model and lay out the affected content.
4. **Save**. [DocxWriter](src/io/docx/writer/DocxWriter.ts) creates DOCX packages. [DocWriter](src/io/doc/DocWriter.ts) writes binary Word streams into an OLE compound file. The layout specifications are collected in [docs/specs](docs/specs/README.md).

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
| `exportFile()` | Returns a `File` in the detected source format. New documents default to DOCX. Override both with `defaultSaveFormat`. |
| `exportFile("doc")` / `exportFile("docx")` | Exports a copy in the requested format without changing the default. |
| `newDocument()` | Creates a blank document. |
| `setLocale(locale)` | Switches between `en` and `zh-CN`. |
| `setReadOnly(active)` | Pass `true` to lock viewing mode or `false` to resume editing. |
| `isReadOnly()` | Returns whether the editor is in viewing mode. |
| `setTopBar(options)` | Updates visibility for the specified top bar controls. |
| `destroy()` | Unmounts the editor and releases listeners and dialogs. |

Choose **View → Viewing** to browse, search, copy, zoom, and print. Select **Return to Editing** or press Esc to resume editing. In the standalone app, add `?mode=view` to the URL or append `&mode=view` to an existing query.

To lock an embedded editor in viewing mode, use `createWordEditor(container, { readOnly: true })`. Only the host can restore editing with `editor.setReadOnly(false)`. The host can still call `open()` and `exportFile()`. Enforce file access permissions on the server.

`topBar` controls `undo`, `redo`, `new`, `open`, `save`, `saveAs`, `print`, and `locale` individually. Set a control to `false` to hide it or `true` to show it. Controls are visible by default. The new `saveAs` control in 0.5.0 follows `save` unless explicitly set. Hide **Open** to use the host page’s file picker. Keyboard shortcuts and editor methods remain available. Zoom controls are on the status bar. The editor ignores the legacy `topBar.zoom` option.

Call `editor.getDocSaveWarnings()` before saving to check known DOC export risks in the current language. A successful rebuild with known risks triggers `onExportWarnings(warnings)` for both toolbar saves and `exportFile("doc")`. Warnings do not cancel saving. Untouched DOC files return the original bytes without triggering the callback. An empty list does not guarantee lossless export.

### Upgrading from 0.4.x to 0.5.0

For hosts that accept only DOCX, set the default format and hide **Save As**. The toolbar, keyboard shortcut and `exportFile()` then produce DOCX directly. An explicit `exportFile("doc")` still exports a DOC copy.

```ts
const editor = createWordEditor(container, {
  defaultSaveFormat: "docx",
  topBar: { saveAs: false },
  onSave: async file => { await uploadDocx(file); },
});
```

Undoing all edits and returning the tracking switch to its original state restores byte-for-byte DOC export, including macros and other unparsed content. Keep the original and check warnings when saving edits.

Provide `onSave(file)` to handle saves from the toolbar or keyboard shortcut. By default the browser downloads the file. After opening a DOC, the default save returns `application/msword`. Store the returned filename and MIME type. Use `onChange` to receive document changes, including open and new, `onLocaleChange` for language changes, and `onImportWarnings` for legacy DOC import warnings. The editor reports toolbar open and save errors through `onError`.

Give the container an explicit height. In React or Vue, create the editor after mounting and call `destroy()` on unmount. The current version supports one mounted instance per page.

### In the browser

1. Click **Open** to select a local `.docx` or `.doc` file, or choose **New**.
2. Use the top toolbar to edit. Double-click a header or footer to edit it. Select a table cell for table layout tools.
3. Click **Save** or press `Ctrl+S` / `Cmd+S` to download in the original format. Use the arrow next to **Save** to choose DOC or DOCX.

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
