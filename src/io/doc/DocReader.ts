import { renumberStory } from "../../edit/OutlineNumbering";
import { HeaderFooterResolver } from "../../layout/page/HeaderFooterResolver";
import { Block } from "../../model/block/Block";
import { Paragraph } from "../../model/block/Paragraph";
import { Document } from "../../model/document/Document";
import { assignSections, fieldKind, type FieldKind } from "../../model/document/PageLabel";
import { hyperlinkTarget, type TextLink } from "../../model/field/TextLink";
import { mergeParagraphAttrs } from "../../model/style/ParagraphAttrs";
import type { RunStyle } from "../../model/style/RunStyle";
import { BinaryWord, DOC_TABLE, type Sprm } from "./BinaryWord";
import { binaryView, isCompoundFile } from "./CompoundFile";
import { Drawing } from "../../model/inline/Drawing";
import { listParagraphBase, readNumbering } from "./DocNumbering";
import { readFloatingPictures, readInlinePicture } from "./DocPictures";
import { readHeadersAndFooters, readSections } from "./DocSections";
import { byteProperty, DocStyles, docStyleId, paragraphProperties, property } from "./DocStyles";
import { numberNotes } from "../../model/review/Review";
import { DocRevisions } from "./DocRevisions";
import { bindDocumentToc, tocInstructionLevel } from "../../model/toc/Toc";
import { DocBookmarks } from "./DocBookmarks";
import { fieldTypes, linkInstruction } from "./DocFields";
import { readMetadata } from "./DocMetadata";
import { DocReview } from "./DocReview";
import { DocTable } from "./DocTables";

interface FieldState {
  start: number;
  result: boolean;
  instruction?: string;
  kind?: FieldKind;
  link?: TextLink;
  starts?: boolean;
  toc?: boolean;
  resultStart?: number;
}

export interface DocImport {
  document: Document;
  warnings: string[];
}

/** Imports unencrypted Word binary documents into the editor's document model. */
export class DocReader {
  static matches(data: ArrayBuffer): boolean {
    return isCompoundFile(data);
  }

  async read(data: ArrayBuffer): Promise<DocImport> {
    try {
      return await new DocImportSession(new BinaryWord(data)).read();
    } catch (error) {
      if (error instanceof RangeError) throw new Error(".doc 文件不完整或包含无效的二进制记录", { cause: error });
      throw error;
    }
  }
}

export function readDocSettings(settings: DataView, document: Document): void {
  if (settings.byteLength >= 12) {
    document.mirrorMargins = !!(settings.getUint8(6) & 0x20);
    document.gutterAtTop = settings.byteLength >= 84 && !!(settings.getUint8(83) & 0x80);
    document.trackRevisions = (settings.getUint8(5) & 0x80) !== 0; // DopBase.fRevMarking
    document.evenAndOddHeaders = (settings.getUint8(0) & 1) !== 0;
    document.defaultTabStopTwip = settings.getUint16(10, true) || undefined;
  }
  if (settings.byteLength >= 92) {
    // Dop97 的 DopTypography.iJustification 占第 1、2 位。
    const typography = settings.getUint16(90, true);
    document.kernPunctuation = !!(typography & 1);
    const spacing = (typography >> 1) & 3;
    document.characterSpacingControl = (["doNotCompress", "compressPunctuation", "compressPunctuationAndJapaneseKana"] as const)[spacing];
  }
  if (settings.byteLength >= 544) {
    // Dop2000.copts 从 508 开始。copts80 后的第 3 位是反向的 fDontAdjustLineHeightInTable。
    document.adjustLineHeightInTable = (settings.getUint8(512) & 0x08) === 0;
  }
}

class DocImportSession {
  private readonly revisions: DocRevisions;
  private readonly bookmarks: DocBookmarks;
  private readonly review: DocReview;
  private readonly styles: DocStyles;
  private readonly numbering: Document["numbering"];
  private readonly warnings = new Set<string>();
  private paragraphId = 0;
  private floating = new Map<number, Drawing>();
  private readonly pictures: { block: Block; offset: number; prefix?: RunStyle }[] = [];

  constructor(private readonly binary: BinaryWord) {
    this.revisions = new DocRevisions(binary);
    this.bookmarks = new DocBookmarks(binary);
    this.review = new DocReview(binary);
    this.styles = new DocStyles(binary);
    this.numbering = readNumbering(binary, this.styles);
  }

  async read(): Promise<DocImport> {
    if (this.binary.text.includes("\x08")) this.floating = await readFloatingPictures(this.binary);
    const sections = readSections(this.binary);
    const boundaries = new Set(sections.slice(1).map(({ start }) => start));
    const document = this.story(0, this.binary.bodyLength, "body", boundaries);
    document.sections = sections.map(({ section }) => section);
    const settings = binaryView(this.binary.table(DOC_TABLE.settings));
    readDocSettings(settings, document);
    readHeadersAndFooters(this.binary, document, (start, end, kind) => this.story(start, end, kind));
    assignSections(document);
    bindDocumentToc(document, { keepDocPageText: true });
    if (this.bookmarks.incomplete) this.warnings.add("部分书签");
    HeaderFooterResolver.inherit(document);
    document.comments = this.review.comments;
    document.footnotes = this.review.footnotes;
    document.endnotes = this.review.endnotes;
    if (this.review.references.size) numberNotes(document);
    if (this.revisions.incomplete) this.warnings.add("部分修订信息");
    if (this.review.incomplete) this.warnings.add("部分批注、脚注或尾注");
    if (this.binary.hasTextBoxes) this.warnings.add("文本框内容");
    if (this.binary.hasObjects) this.warnings.add("嵌入对象");
    await this.loadPictures();
    readMetadata(this.binary.compound, document, this.warnings);
    return { document, warnings: [...this.warnings] };
  }

  private story(start: number, end: number, kind: "body" | "header" | "footer", boundaries = new Set<number>()): Document {
    const document = new Document();
    document.kind = kind;
    document.styles = this.styles.sheet;
    document.numbering = this.numbering;
    const fields: FieldState[] = [];
    const tables: DocTable[] = [];
    let paragraphStart = start;
    for (let cp = start; cp < end; cp++) {
      const char = this.binary.text.charCodeAt(cp);
      const sectionEnd = boundaries.has(cp + 1);
      if (char !== 0x0d && char !== 0x07 && !sectionEnd && cp + 1 !== end) continue;
      const format = this.binary.paragraphAt(cp);
      const inTable = byteProperty(format.properties, 0x2416) === 1;
      const depth = inTable ? Math.min(63, Math.max(1, property(format.properties, 0x6649)?.getInt32(0, true) ?? 1)) : 0;
      this.closeTables(tables, depth);
      while (tables.length < depth) {
        const parent = tables.at(-1)?.activeCell() ?? document;
        tables.push(new DocTable(parent, new Paragraph(++this.paragraphId)));
      }
      const table = tables.at(-1);
      const rowEnd = table && (depth === 1 ? byteProperty(format.properties, 0x2417) : byteProperty(format.properties, 0x244c)) === 1;
      const cellEnd = table && (depth === 1 ? char === 0x07 : byteProperty(format.properties, 0x244b) === 1);
      const terminates = char === 0x0d || char === 0x07 || (char === 0x0c && sectionEnd);
      const mark = terminates ? this.binary.characterAt(cp).properties : undefined;
      if (mark) this.revisions.checkParagraphMark(mark);
      const paragraph = this.paragraph(paragraphStart, terminates ? cp : cp + 1, format, fields, mark);
      if (kind === "body") this.bookmarks.attach(paragraph, paragraphStart, cp);
      if (rowEnd && table) {
        if (paragraph.getFullText() || paragraph.blocks.some((block) => block.isDrawing)) {
          table.activeCell().addParagraph(paragraph);
          table.endCell();
        }
        table.endRow(format.properties);
      } else if (table) {
        table.activeCell().addParagraph(paragraph);
        if (cellEnd) table.endCell();
      } else {
        document.addParagraph(paragraph);
      }
      if (sectionEnd) {
        this.closeTables(tables, 0);
        const tail = document.paragraphs.tail?.data;
        if (tail?.isTable) {
          const marker = this.emptyParagraph();
          marker.attrs.endsSection = true;
          document.addParagraph(marker);
        } else if (tail) tail.attrs.endsSection = true;
      }
      paragraphStart = cp + 1;
    }
    this.closeTables(tables, 0);
    if (!document.paragraphs.head) document.addParagraph(this.emptyParagraph());
    renumberStory(document);
    return document;
  }

  private closeTables(tables: DocTable[], depth: number): void {
    while (tables.length > depth) tables.pop()!.finish();
  }

  private emptyParagraph(): Paragraph {
    const paragraph = new Paragraph(++this.paragraphId);
    paragraph.addBlock(new Block());
    return paragraph;
  }

  private paragraph(start: number, end: number, format: { style: number; properties: Sprm[] }, fields: FieldState[], mark?: Sprm[]): Paragraph {
    const id = docStyleId(format.style);
    const sheet = this.styles.sheet;
    const definition = sheet.get(id);
    const resolved = sheet.getResolved(definition?.type === "paragraph" ? id : sheet.defaultParagraphStyleId ?? "");
    const paragraph = new Paragraph(++this.paragraphId);
    paragraph.documentIndentFontSizePx = sheet.docDefaultRun?.fontSizePx;
    const inherited = mergeParagraphAttrs(sheet.docDefaults, resolved.paragraphAttrs);
    const direct = paragraphProperties(format.properties, inherited.tabs);
    const numId = direct.numId ?? inherited.numId;
    const ilvl = direct.ilvl ?? inherited.ilvl ?? "0";
    const level = numId && numId !== "0" ? this.numbering.getLevel(numId, ilvl) : undefined;
    if (numId && numId !== "0" && !level) this.warnings.add("部分自动编号");
    paragraph.attrs = mergeParagraphAttrs(level ? listParagraphBase(inherited, level, direct) : inherited, direct);
    if (definition?.type === "paragraph") paragraph.attrs.styleId = id;
    paragraph.inheritedRunStyle = { ...sheet.docDefaultRun, ...resolved.runStyle };

    let picturePrefix: RunStyle | undefined;
    for (let cp = start; cp < end;) {
      const run = this.binary.characterAt(cp);
      let next = Math.min(end, run.end, this.review.nextBoundary(cp));
      // Avoid splitting a surrogate pair when Word's text pieces end between its code units.
      const boundary = this.binary.text.charCodeAt(next);
      const last = this.binary.text.charCodeAt(next - 1);
      if (next < end && boundary >= 0xdc00 && boundary <= 0xdfff && last >= 0xd800 && last <= 0xdbff) next++;
      const style = this.styles.runProperties(run.properties, paragraph.inheritedRunStyle);
      const first = paragraph.blocks.length;
      // Some legacy files place a special slash with a null picture offset
      // before an inline picture. It is not a printable slash in Word.
      if (cp + 1 < end && run.end === cp + 1 && this.binary.text.startsWith("/\x01", cp)
          && byteProperty(run.properties, 0x0855) === 1 && property(run.properties, 0x6a03)?.getUint32(0, true) === 0
          && !fields.some(field => !field.result) && this.isInlinePicture(cp + 1)) {
        picturePrefix = style;
      } else {
        this.appendRun(paragraph, cp, next, style, run.properties, fields, picturePrefix);
        picturePrefix = undefined;
      }
      const revision = this.revisions.read(run.properties, cp, next);
      for (let i = first; i < paragraph.blocks.length; i++) {
        const block = paragraph.blocks[i];
        if (revision && !block.commentRef) block.revision = revision;
        this.review.mark(block);
      }
      cp = next;
    }
    // A paragraph mark can have different metrics from the last text run.
    if (mark) paragraph.paragraphMarkStyle = this.styles.runProperties(mark, paragraph.inheritedRunStyle);
    if (!paragraph.blocks.length) {
      const block = new Block();
      block.style = paragraph.paragraphMarkStyle ? { ...paragraph.paragraphMarkStyle } : paragraph.inheritedRunStyle;
      paragraph.addBlock(block);
    }
    return paragraph;
  }

  private isInlinePicture(cp: number): boolean {
    const { properties } = this.binary.characterAt(cp);
    return byteProperty(properties, 0x0855) === 1 && byteProperty(properties, 0x0806) !== 1
      && byteProperty(properties, 0x0856) !== 1 && !!property(properties, 0x6a03);
  }

  private appendRun(paragraph: Paragraph, start: number, end: number, style: RunStyle, properties: Sprm[], fields: FieldState[], prefix?: RunStyle): void {
    const source = this.binary.text;
    const text = source.slice(start, end);
    const controls = /[\x00-\x1f\ufffe\uffff]/g;
    let at = 0;
    for (let match = controls.exec(text); match; match = controls.exec(text)) {
      this.appendText(paragraph, text.slice(at, match.index), style, fields);
      at = match.index + 1;
      const char = match[0].charCodeAt(0);
      if (char >= 0x13 && char <= 0x15) {
        this.advanceField(paragraph, fields, char, start + match.index);
        continue;
      }
      if (fields.some((field) => !field.result)) continue;
      if (char === 0x05 || char === 0x02) {
        const reference = this.review.references.get(start + match.index);
        if (reference) paragraph.addBlock(Object.assign(new Block(), reference, { style }));
      } else if (char === 0x09 || char === 0x0b) {
        this.appendText(paragraph, char === 0x09 ? "\t" : "\n", style, fields);
      } else if (char === 0x0c || char === 0x0e) {
        const block = new Block();
        block.style = style;
        block.charType = char === 0x0e ? "column" : "page";
        paragraph.addBlock(block);
      } else if (char === 0x1e || char === 0x1f) {
        this.appendText(paragraph, char === 0x1e ? "\u2011" : "\u00ad", style, fields);
      } else if (char === 0x01 && byteProperty(properties, 0x0806) !== 1) {
        const offset = property(properties, 0x6a03)?.getInt32(0, true);
        if (offset === undefined || byteProperty(properties, 0x0856) === 1) {
          this.warnings.add("部分图片和绘图对象");
        } else {
          const block = new Block();
          block.style = style;
          block.drawing = new Drawing();
          paragraph.addBlock(block);
          this.pictures.push({ block, offset, prefix: match.index === 0 ? prefix : undefined });
        }
      } else if (char === 0x08) {
        const drawing = this.floating.get(start + match.index);
        if (!drawing) {
          this.warnings.add("部分图片和绘图对象");
          continue;
        }
        const block = new Block();
        block.style = style;
        block.drawing = drawing;
        paragraph.hasAnchor = true;
        paragraph.addBlock(block);
        if (!drawing.url && !drawing.shape) this.warnings.add("部分图片和绘图对象的预览");
      }
    }
    this.appendText(paragraph, text.slice(at), style, fields);
  }

  private async loadPictures(): Promise<void> {
    const images = new Map<number, Drawing | undefined>();
    for (const { block, offset, prefix } of this.pictures) {
      if (!images.has(offset)) {
        images.set(offset, await readInlinePicture(this.binary.data, this.binary.word, offset));
      }
      const image = images.get(offset);
      block.drawing = image ? Object.assign(new Drawing(), image) : undefined;
      if (block.drawing && prefix) block.drawing.docPicturePrefix = prefix;
      if (!image?.url) this.warnings.add("部分图片和绘图对象的预览");
    }
  }

  private appendText(paragraph: Paragraph, text: string, style: RunStyle, fields: FieldState[]): void {
    if (!text || fields.some((field) => !field.result)) return;
    const block = new Block();
    block.text = text;
    block.style = style;
    const field = fields.at(-1);
    if (field?.kind) {
      block.field = field.kind;
      block.fieldInstr = field.instruction;
      block.startsField = field.starts;
      field.starts = false;
    }
    block.link = field?.link;
    paragraph.addBlock(block);
  }

  private advanceField(paragraph: Paragraph, fields: FieldState[], char: number, cp: number): void {
    if (char === 0x13) fields.push({ start: cp + 1, result: false });
    else if (char === 0x15) {
      const closed = fields.pop();
      if (closed?.kind && closed.resultStart === cp) {
        paragraph.addBlock(Object.assign(new Block(), {
          field: closed.kind, fieldInstr: closed.instruction, startsField: true,
        }));
      }
      if (closed?.toc) {
        paragraph.tocHint ??= { instruction: "", fieldEnd: false };
        paragraph.tocHint.fieldEnd = true;
        paragraph.tocHint.endsToc = true;
      }
    } else {
      const field = fields.at(-1);
      if (!field || field.result) return;
      field.result = true;
      // Word can append a hidden object marker to an internal link or page reference.
      if (fields.some(parent => !parent.result)) return;
      const instruction = this.binary.text.slice(field.start, cp).replace(/\x01/g, "").trim();
      if (/[\x13-\x15]/.test(instruction)) {
        this.warnings.add("部分域或链接");
        return;
      }
      const kind = fieldKind(instruction);
      if (tocInstructionLevel(instruction) != null) {
        field.toc = true;
        paragraph.tocHint = { instruction, fieldEnd: false };
      } else if (kind && kind !== "HYPERLINK" && Object.hasOwn(fieldTypes, kind)) {
        field.kind = kind;
        field.resultStart = cp + 1;
        field.instruction = instruction;
        field.starts = true;
      } else if (kind === "HYPERLINK") {
        const link = hyperlinkTarget(instruction);
        if (link?.anchor && fields.some(parent => parent.toc)) {
          paragraph.tocHint ??= { instruction: "", fieldEnd: false };
          paragraph.tocHint.anchor = link.anchor;
        } else if (linkInstruction(link)) field.link = link;
        else this.warnings.add("部分域或链接");
      } else if (/^EMBED\b/i.test(instruction)) this.warnings.add("嵌入对象");
      else this.warnings.add("部分域或链接");
    }
  }
}
