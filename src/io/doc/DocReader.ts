import { renumberStory } from "../../edit/OutlineNumbering";
import { HeaderFooterResolver } from "../../layout/page/HeaderFooterResolver";
import { Block } from "../../model/block/Block";
import { Paragraph } from "../../model/block/Paragraph";
import { Document } from "../../model/document/Document";
import { assignSections, fieldKind, type FieldKind } from "../../model/document/PageLabel";
import { hyperlinkTarget, type TextLink } from "../../model/field/TextLink";
import type { RunStyle } from "../../model/style/RunStyle";
import { BinaryWord, DOC_TABLE, type Sprm } from "./BinaryWord";
import { binaryView, isCompoundFile } from "./CompoundFile";
import { Drawing } from "../../model/inline/Drawing";
import { readNumbering } from "./DocNumbering";
import { readFloatingPictures, readInlinePicture } from "./DocPictures";
import { readHeadersAndFooters, readSections } from "./DocSections";
import { byteProperty, DocStyles, docStyleId, paragraphProperties, property } from "./DocStyles";
import { DocTable } from "./DocTables";

interface FieldState {
  start: number;
  result: boolean;
  instruction?: string;
  kind?: FieldKind;
  link?: TextLink;
  starts?: boolean;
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
    document.evenAndOddHeaders = (settings.getUint8(0) & 1) !== 0;
    document.defaultTabStopTwip = settings.getUint16(10, true) || undefined;
  }
  if (settings.byteLength >= 92) {
    // Dop97 的 DopTypography.iJustification 占第 1、2 位。
    const spacing = (settings.getUint16(90, true) >> 1) & 3;
    document.characterSpacingControl = (["doNotCompress", "compressPunctuation", "compressPunctuationAndJapaneseKana"] as const)[spacing];
  }
  if (settings.byteLength >= 544) {
    // Dop2000.copts 从 508 开始。copts80 后的第 3 位是反向的 fDontAdjustLineHeightInTable。
    document.adjustLineHeightInTable = (settings.getUint8(512) & 0x08) === 0;
  }
}

class DocImportSession {
  private readonly styles: DocStyles;
  private readonly numbering: Document["numbering"];
  private readonly warnings = new Set<string>();
  private paragraphId = 0;
  private floating = new Map<number, Drawing>();
  private readonly pictures: { block: Block; offset: number }[] = [];

  constructor(private readonly binary: BinaryWord) {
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
    HeaderFooterResolver.inherit(document);
    if (this.binary.hasOtherStories) this.warnings.add("脚注、尾注、批注及文本框内容");
    if (this.binary.hasObjects) this.warnings.add("嵌入对象");
    await this.loadPictures();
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
      const paragraph = this.paragraph(paragraphStart, terminates ? cp : cp + 1, format, fields);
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

  private paragraph(start: number, end: number, format: { style: number; properties: Sprm[] }, fields: FieldState[]): Paragraph {
    const id = docStyleId(format.style);
    const sheet = this.styles.sheet;
    const definition = sheet.get(id);
    const resolved = sheet.getResolved(definition?.type === "paragraph" ? id : sheet.defaultParagraphStyleId ?? "");
    const paragraph = new Paragraph(++this.paragraphId);
    paragraph.documentIndentFontSizePx = sheet.docDefaultRun?.fontSizePx;
    paragraph.attrs = { ...sheet.docDefaults, ...resolved.paragraphAttrs, ...paragraphProperties(format.properties) };
    if (definition?.type === "paragraph") paragraph.attrs.styleId = id;
    paragraph.inheritedRunStyle = { ...sheet.docDefaultRun, ...resolved.runStyle };
    const { numId, ilvl } = paragraph.attrs;
    if (numId && numId !== "0" && !this.numbering.getLevel(numId, ilvl ?? "0")) {
      this.warnings.add("部分自动编号");
    }

    for (let cp = start; cp < end;) {
      const run = this.binary.characterAt(cp);
      let next = Math.min(end, run.end);
      // Avoid splitting a surrogate pair when Word's text pieces end between its code units.
      const boundary = this.binary.text.charCodeAt(next);
      const last = this.binary.text.charCodeAt(next - 1);
      if (next < end && boundary >= 0xdc00 && boundary <= 0xdfff && last >= 0xd800 && last <= 0xdbff) next++;
      const style = this.styles.runProperties(run.properties, paragraph.inheritedRunStyle);
      this.appendRun(paragraph, cp, next, style, run.properties, fields);
      cp = next;
    }
    if (!paragraph.blocks.length) {
      const block = new Block();
      block.style = paragraph.inheritedRunStyle;
      paragraph.addBlock(block);
    }
    return paragraph;
  }

  private appendRun(paragraph: Paragraph, start: number, end: number, style: RunStyle, properties: Sprm[], fields: FieldState[]): void {
    const source = this.binary.text;
    const text = source.slice(start, end);
    const controls = /[\x00-\x1f\ufffe\uffff]/g;
    let at = 0;
    for (let match = controls.exec(text); match; match = controls.exec(text)) {
      this.appendText(paragraph, text.slice(at, match.index), style, fields);
      at = match.index + 1;
      const char = match[0].charCodeAt(0);
      if (char >= 0x13 && char <= 0x15) {
        this.advanceField(fields, char, start + match.index);
        continue;
      }
      if (fields.some((field) => !field.result)) continue;
      if (char === 0x09 || char === 0x0b) {
        this.appendText(paragraph, char === 0x09 ? "\t" : "\n", style, fields);
      } else if (char === 0x0c) {
        const block = new Block();
        block.style = style;
        block.charType = "page";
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
          this.pictures.push({ block, offset });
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
        if (!drawing.url) this.warnings.add("部分图片和绘图对象的预览");
      }
    }
    this.appendText(paragraph, text.slice(at), style, fields);
  }

  private async loadPictures(): Promise<void> {
    const images = new Map<number, Drawing | undefined>();
    for (const { block, offset } of this.pictures) {
      if (!images.has(offset)) {
        images.set(offset, await readInlinePicture(this.binary.data, this.binary.word, offset));
      }
      const image = images.get(offset);
      block.drawing = image ? Object.assign(new Drawing(), image) : undefined;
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

  private advanceField(fields: FieldState[], char: number, cp: number): void {
    if (char === 0x13) fields.push({ start: cp + 1, result: false });
    else if (char === 0x15) fields.pop();
    else {
      const field = fields.at(-1);
      if (!field || field.result) return;
      field.result = true;
      const instruction = this.binary.text.slice(field.start, cp).trim();
      const kind = fieldKind(instruction);
      if (kind === "PAGE" || kind === "NUMPAGES" || kind === "SECTIONPAGES") {
        field.kind = kind;
        field.instruction = instruction;
        field.starts = true;
      } else if (kind === "HYPERLINK") {
        const link = hyperlinkTarget(instruction);
        if (link?.url && /^(https?:|mailto:)/i.test(link.url)) field.link = link;
      }
    }
  }
}
