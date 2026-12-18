import type { Block } from "../../model/block/Block";
import { fieldKind } from "../../model/document/PageLabel";
import type { TextLink } from "../../model/field/TextLink";

// Only write the FLT codes supported by the editor. Unknown fields keep their display text.
export const fieldTypes = {
  REF: 3, STYLEREF: 10, SEQ: 12, TOC: 13, NUMPAGES: 26, PAGE: 33,
  PAGEREF: 37, SECTIONPAGES: 66, HYPERLINK: 88,
};

export function linkInstruction(link?: TextLink): string | undefined {
  if (link?.anchor && !/["\x00-\x1f\\]/.test(link.anchor)) return 'HYPERLINK \\l "' + link.anchor + '"';
  const url = link?.url;
  if (url && /^(https?:|mailto:)/i.test(url) && !/["\x00-\x1f]/.test(url)) return 'HYPERLINK "' + url + '"';
}

export function blockField(block: Block) {
  if (block.drawing || block.commentRef || block.footnoteId || block.endnoteId) return;
  const link = linkInstruction(block.link);
  if (link) return { kind: "HYPERLINK" as const, instruction: link };
  const kind = block.field;
  if (!kind || kind === "HYPERLINK" || !Object.hasOwn(fieldTypes, kind)) return;
  const instruction = block.fieldInstr?.trim() || kind;
  if (fieldKind(instruction) !== kind || /[\x00-\x1f]/.test(instruction)) return;
  return { kind: kind as Exclude<keyof typeof fieldTypes, "TOC" | "HYPERLINK">, instruction };
}
