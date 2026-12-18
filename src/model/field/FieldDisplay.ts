import type { Block } from "../block/Block";
import type { Paragraph } from "../block/Paragraph";
import type { Document } from "../document/Document";
import { fieldValues, formatPageNumber, type FieldValues, type PageLabel } from "../document/PageLabel";
import type { Line } from "../line/Line";
import type { StyleSheet } from "../style/StyleSheet";
import { formatLevelNumber } from "../style/OutlineLabel";
import { outlineLevelOf } from "../toc/Toc";
import { fieldArgs } from "./TextLink";

export interface FieldView {
  values: FieldValues;
  text: Map<Block, string>;
  showMarks?: boolean;
}

export function buildFieldView(document: Document, lines: Line[], labels: PageLabel[], pageHeight: number, now = new Date()): FieldView {
  const values = labels[0] ? fieldValues(labels[0]) : { PAGE: "1", NUMPAGES: "1", SECTIONPAGES: "1" };
  const paragraphs = collectParagraphs(document);
  const seq = sequenceNumbers(paragraphs, document.styles);
  const bookmarkText = new Map<string, string>();
  const bookmarkPage = new Map<string, string>();
  for (const paragraph of paragraphs) {
    if (!paragraph.bookmarks.length) {
      continue;
    }
    const page = pageOf(paragraph, lines, labels, pageHeight);
    for (const name of paragraph.bookmarks) {
      bookmarkText.set(name, paragraph.blocks.map((block) => seq.get(block) ?? block.text).join(""));
      if (page) {
        bookmarkPage.set(name, page);
      }
    }
  }
  const styleRef = styleReferences(paragraphs, document.styles);
  const text = new Map<Block, string>();
  for (const paragraph of paragraphs) {
    for (const [index, block] of paragraph.blocks.entries()) {
      if (!block.field || block.field === "HYPERLINK") continue;
      // A formatted result may cover several runs. Keep each cached piece instead
      // of painting the full resolved value on every run.
      const next = paragraph.blocks[index + 1];
      if (block.startsField === false || (next?.startsField === false && next.field === block.field)) {
        text.set(block, block.text);
        continue;
      }
      const shown = resolveField(block, {
        props: document.props,
        fileName: document.fileName,
        now,
        bookmarkText,
        bookmarkPage,
        seq,
        styleRef,
      });
      if (shown != null) {
        text.set(block, shown);
      }
    }
  }
  return { values, text };
}

interface FieldEnv {
  props: Document["props"];
  fileName?: string;
  now: Date;
  bookmarkText: Map<string, string>;
  bookmarkPage: Map<string, string>;
  seq: Map<Block, string>;
  styleRef: Map<Block, string>;
}

function resolveField(block: Block, env: FieldEnv): string | undefined {
  const instr = block.fieldInstr ?? block.field ?? "";
  const parsed = fieldArgs(instr);
  switch (block.field) {
    case "PAGE":
    case "NUMPAGES":
    case "SECTIONPAGES":
      return undefined;
    case "DATE":
    case "TIME":
      return formatDate(env.now, parsed.switches.get("@"), block.field);
    case "CREATEDATE":
      return formatDate(env.props.created ?? env.now, parsed.switches.get("@"), "DATE");
    case "SAVEDATE":
      return formatDate(env.props.modified ?? env.now, parsed.switches.get("@"), "DATE");
    case "AUTHOR":
      return env.props.creator || block.text;
    case "TITLE":
      return env.props.title || block.text;
    case "FILENAME":
      return env.fileName || block.text;
    case "REF":
      if ([...parsed.switches.keys()].some(key => key !== "h" && key !== "*")) return block.text;
      return env.bookmarkText.get(parsed.args[0] ?? "") ?? block.text;
    case "PAGEREF":
      return env.bookmarkPage.get(parsed.args[0] ?? "") ?? block.text;
    case "STYLEREF":
      return env.styleRef.get(block) ?? block.text;
    case "SEQ":
      return env.seq.get(block) ?? block.text;
    default:
      return undefined;
  }
}

function formatDate(date: Date, picture: string | undefined, kind: string): string {
  const pattern = picture || (kind === "TIME" ? "HH:mm" : "yyyy-MM-dd");
  const minutes = /h|s/i.test(pattern);
  return pattern.replace(/'(?:[^']*)'|yyyy|yy|MM|M|dd|d|HH|H|hh|h|mm|m|ss|s/g, (token) => {
    if (token.startsWith("'")) {
      return token.slice(1, -1);
    }
    const month = date.getMonth() + 1;
    const minute = date.getMinutes();
    switch (token) {
      case "yyyy":
        return String(date.getFullYear());
      case "yy":
        return String(date.getFullYear()).slice(-2);
      case "MM":
        return pad(month);
      case "M":
        return String(month);
      case "dd":
        return pad(date.getDate());
      case "d":
        return String(date.getDate());
      case "HH":
        return pad(date.getHours());
      case "H":
        return String(date.getHours());
      case "hh":
        return pad(date.getHours() % 12 || 12);
      case "h":
        return String(date.getHours() % 12 || 12);
      case "mm":
        return pad(minutes ? minute : month);
      case "m":
        return String(minutes ? minute : month);
      case "ss":
        return pad(date.getSeconds());
      case "s":
        return String(date.getSeconds());
      default:
        return token;
    }
  });
}

function sequenceNumbers(paragraphs: Paragraph[], styles: StyleSheet): Map<Block, string> {
  const headings = new Map<number, Paragraph>();
  const lastHeading = new Map<string, Paragraph>();
  const counts = new Map<string, number>();
  const result = new Map<Block, string>();
  for (const paragraph of paragraphs) {
    const level = outlineLevelOf(paragraph, styles);
    if (level) headings.set(level, paragraph);
    for (const block of paragraph.blocks) {
      if (block.field !== "SEQ" || block.startsField === false || block.revision?.kind === "del") continue;
      const parsed = fieldArgs(block.fieldInstr ?? "");
      const token = parsed.args[0]?.toLowerCase() ?? "";
      const name = token === "图" ? "figure" : token === "表" ? "table" : token;
      const heading = headings.get(Number(parsed.switches.get("s")));
      if (heading && lastHeading.get(name) !== heading) {
        counts.delete(name);
        lastHeading.set(name, heading);
      }
      const reset = parsed.switches.get("r");
      const previous = counts.get(name) ?? 0;
      // Imported chapter sequences may skip numbers or include objects outside the
      // text stream. Keep Word's cached values and continue from them for new fields.
      if (parsed.switches.has("s") && block.text.trim() && !reset && !parsed.switches.has("c")) {
        const saved = Number(block.text);
        if (Number.isSafeInteger(saved)) counts.set(name, saved);
        result.set(block, block.text);
        continue;
      }
      const next = reset && /^-?\d+$/.test(reset) ? Number(reset)
        : parsed.switches.has("c") ? previous : previous + 1;
      counts.set(name, next);
      const format = parsed.switches.get("*")?.toLowerCase();
      if (!format || format === "arabic" || format === "mergeformat") result.set(block, String(next));
    }
  }
  return result;
}

function styleReferences(paragraphs: Paragraph[], styles: StyleSheet): Map<Block, string> {
  const result = new Map<Block, string>();
  paragraphs.forEach((paragraph, index) => {
    for (const block of paragraph.blocks) {
      if (block.field !== "STYLEREF") {
        continue;
      }
      const parsed = fieldArgs(block.fieldInstr ?? "");
      const wanted = parsed.args[0] ?? "";
      const numbered = parsed.switches.has("s") || parsed.switches.has("n");
      for (let cursor = index; cursor >= 0; cursor -= 1) {
        if (styleMatches(paragraphs[cursor], styles, wanted)) {
          const target = paragraphs[cursor];
          const serial = target.attrs.titleSerial;
          const number = serial && (parsed.switches.has("s")
            ? formatLevelNumber(serial.serial, serial.numFmt)
            : serial.label.replace(/[.、\s]+$/, ""));
          const value = numbered ? number : target.getFullText();
          if (value) result.set(block, value);
          break;
        }
      }
    }
  });
  return result;
}

function styleMatches(paragraph: Paragraph, styles: StyleSheet, wanted: string): boolean {
  const key = wanted.trim().toLowerCase();
  if (!key) {
    return false;
  }
  if (/^[1-9]$/.test(key)) return outlineLevelOf(paragraph, styles) === Number(key);
  const styleId = paragraph.attrs.styleId ?? "";
  const name = styleId ? (styles.get(styleId)?.name ?? "") : "";
  return styleId.toLowerCase() === key || name.toLowerCase() === key;
}

function pageOf(paragraph: Paragraph, lines: Line[], labels: PageLabel[], pageHeight: number): string | undefined {
  const line = lines.find((item) => item.paragraph === paragraph && item.type !== "page");
  if (!line || pageHeight <= 0) {
    return undefined;
  }
  const index = Math.min(labels.length - 1, Math.max(0, line.pageIndex ?? Math.floor(line.top / pageHeight)));
  const label = labels[index];
  return label ? formatPageNumber(label.pageNumber, label.fmt) : undefined;
}

function collectParagraphs(document: Document): Paragraph[] {
  const found: Paragraph[] = [];
  const visit = (story: Document): void => {
    story.paragraphs.each((node) => {
      found.push(node.data);
      const table = node.data.table;
      if (!table) {
        return;
      }
      for (const row of table.rows) {
        for (const cell of row.cells) {
          visit(cell.document);
        }
      }
    });
  };
  visit(document);
  return found;
}

function pad(value: number): string {
  return String(value).padStart(2, "0");
}
