import type { Document } from "../../../model/document/Document";
import type { ParagraphAttrs } from "../../../model/style/ParagraphAttrs";
import type { RunStyle } from "../../../model/style/RunStyle";
import type { ResolvedStyle, StyleDefinition } from "../../../model/style/StyleSheet";
import { headingLevelFromName, tocStyleLevel } from "../../../model/toc/Toc";
import { pxToTwip } from "../../../shared/units";
import { listParagraphBase } from "../DocNumbering";
import { Bytes } from "./Bytes";
import type { Properties } from "./Properties";

const CUSTOM = 0xffe;
const NIL = 0xfff;

function builtin(style: StyleDefinition, defaultId?: string): number {
  if (style.docBuiltin != null) return style.docBuiltin;
  if (style.type === "character") return style.styleId === "DefaultParagraphFont" ? 65 : CUSTOM;
  if (style.styleId === defaultId || (!defaultId && style.styleId === "Normal")) return 0;
  const toc = tocStyleLevel(style.styleId, style.name);
  if (toc) return 18 + toc;
  return headingLevelFromName(style.styleId) ?? CUSTOM;
}

// The model holds resolved values. Leave equal properties on their parent style
// so later changes to that style also affect paragraphs and text in Word.
function overrides<T extends object>(value: T, base: T): T {
  const result = { ...value };
  for (const key of Object.keys(value) as (keyof T)[]) {
    if (value[key] === base[key]) delete result[key];
  }
  return result;
}

function addUpx(style: Bytes, properties: Bytes) {
  style.u16(properties.length).add(properties.bytes()).align(2);
}

export class StyleWriter {
  private slots: (StyleDefinition | undefined)[] = Array(15);
  private indices = new Map<string, number>();
  private toc = new Map<number, number>();
  private resolved = new Map<number, ResolvedStyle>();
  private paragraphRun: RunStyle = {};

  constructor(private doc: Document, private props: Properties) {
    const used = new Set<number>();
    for (const style of doc.styles.list()) {
      if (style.type && style.type !== "paragraph" && style.type !== "character") continue;
      let id = builtin(style, doc.styles.defaultParagraphStyleId);
      if (used.has(id)) id = CUSTOM;
      used.add(id);
      // The first 15 istds are reserved, including Normal, Heading 1..9 and Default Paragraph Font.
      const original = Number(/^DocStyle(\d+)$/.exec(style.styleId)?.[1]);
      const available = original >= 11 && original < 0xffe && !this.slots[original];
      const index = id <= 9 ? id : id === 65 ? 10 : available ? original : this.slots.length;
      this.slots[index] = { ...style, docBuiltin: id };
      this.indices.set(style.styleId, index);
      if (id >= 19 && id <= 27) this.toc.set(id - 18, index);
    }
    this.slots[0] ??= { styleId: "Normal", docBuiltin: 0 };
    this.slots[10] ??= { styleId: "DefaultParagraphFont", name: "Default Paragraph Font", type: "character", docBuiltin: 65 };
    this.indices.set(this.slots[0].styleId, 0);
    for (const p of doc.paragraphs.toArray()) {
      const level = p.toc?.level;
      if (!level || level < 1 || level > 9 || this.toc.has(level)) continue;
      this.toc.set(level, this.slots.length);
      this.slots.push({ styleId: "TOC" + level, name: "TOC " + level, docBuiltin: 18 + level, basedOn: this.slots[0].styleId });
    }
    if (this.slots.length > 0xffe) throw new Error("样式数量超出 DOC 限制，请另存为 DOCX。");
  }

  private resolve(index: number): ResolvedStyle {
    const cached = this.resolved.get(index);
    if (cached) return cached;
    const style = this.slots[index];
    const value = this.doc.styles.getResolved(style?.styleId ?? "");
    this.resolved.set(index, value);
    return value;
  }

  write(): Uint8Array {
    const defaults = this.doc.styles.docDefaultRun;
    const out = new Bytes().u16(18).u16(this.slots.length).u16(10).u16(1).u16(0x5b).u16(15).u16(0)
      .u16(this.props.fontIndex(defaults.wAscii, 0)).u16(this.props.fontIndex(defaults.wEastAsia, 3))
      .u16(this.props.fontIndex(defaults.wHAnsi, 0));
    for (const [index, definition] of this.slots.entries()) {
      if (!definition) { out.u16(0); continue; }
      const character = definition.type === "character";
      const parent = definition.basedOn ? this.indices.get(definition.basedOn) : undefined;
      const base = parent != null && parent !== index ? parent : NIL;
      const name = (definition.name || definition.styleId).replace(/\0/g, "").slice(0, 255);
      const style = new Bytes().u16(definition.docBuiltin ?? CUSTOM).u16((base << 4) | (character ? 2 : 1))
        .u16((index << 4) | (character ? 1 : 2)).zeros(4).u16(name.length).text(name).u16(0);
      if (!character) {
        const attrs = index === 0 ? { ...this.doc.styles.docDefaults, ...definition.paragraphAttrs } : definition.paragraphAttrs;
        addUpx(style, this.props.paragraph(attrs ?? {}, index));
      }
      const run = index === 0 ? { ...defaults, ...definition.runStyle } : definition.runStyle;
      addUpx(style, this.props.run(run ?? {}, base === NIL ? {} : this.resolve(base).runStyle));
      style.set16(6, style.length);
      out.u16(style.length).add(style.bytes());
    }
    return out.bytes();
  }

  paragraph(attrs: ParagraphAttrs, tocLevel?: number): Bytes {
    const id = attrs.styleId ?? attrs.resolvedStyleId;
    const named = id != null ? this.indices.get(id) : undefined;
    const index = tocLevel ? this.toc.get(tocLevel) ?? 0 : named ?? 0;
    const base = this.resolve(index);
    this.paragraphRun = base.runStyle;
    const numId = attrs.numId ?? base.paragraphAttrs.numId;
    const ilvl = attrs.ilvl ?? base.paragraphAttrs.ilvl ?? "0";
    const level = numId && numId !== "0" ? this.doc.numbering.getLevel(numId, ilvl) : undefined;
    // Keep inherited indents on the list, including when a paragraph resets one to zero.
    const direct = overrides(attrs, level ? listParagraphBase(base.paragraphAttrs, level, attrs) : base.paragraphAttrs);
    // Some sprms encode a pair as a unit. Keep the other half even if inherited.
    if (direct.numId != null) direct.ilvl = attrs.ilvl ?? base.paragraphAttrs.ilvl;
    if (direct.line != null || direct.lineRule != null) {
      direct.line = attrs.line ?? base.paragraphAttrs.line;
      direct.lineRule = attrs.lineRule ?? base.paragraphAttrs.lineRule;
    }
    const inherited = base.paragraphAttrs.tabs;
    if (direct.tabs && inherited) {
      const positions = new Map(inherited.map(tab => [pxToTwip(tab.posPx), tab]));
      direct.tabs = direct.tabs.filter(tab => {
        const previous = positions.get(pxToTwip(tab.posPx));
        return previous?.val !== tab.val || previous.leader !== tab.leader;
      });
    }
    return this.props.paragraph(direct, index);
  }

  run(style: RunStyle): Bytes {
    const index = style.characterStyleId ? this.indices.get(style.characterStyleId) : undefined;
    const base = index ? { ...this.paragraphRun, ...this.resolve(index).runStyle } : this.paragraphRun;
    const direct = overrides(style, base);
    if (direct.wAscii && style.wHAnsi) direct.wHAnsi = style.wHAnsi;
    const properties = this.props.run(direct);
    return index ? new Bytes().u16(0x4a30).u16(index).add(properties.bytes()) : properties;
  }
}
