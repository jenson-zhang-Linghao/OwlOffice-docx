import { HeaderFooterResolver } from "../layout/page/HeaderFooterResolver";
import { Block } from "../model/block/Block";
import { Paragraph } from "../model/block/Paragraph";
import { Document } from "../model/document/Document";
import type { PageNumberField } from "../model/document/PageLabel";
import type { HeaderFooterType } from "../model/document/DocumentKind";
import { Section } from "../model/document/Section";
import { WordStreamBuilder } from "../model/flatten/WordStreamBuilder";
import { CaretPos } from "../selection/CaretPos";
import { storyEquals, storyKind, storySection, type StoryRef } from "../selection/StoryRef";
import { copyBandStory } from "./CopyBandStory";
import type { EditCommand } from "./EditCommand";
import type { EditContext } from "./EditContext";
import { EditImpact } from "./EditImpact";

export type BandSlot = "header" | "footer";
export interface BandTarget {
  sectionIndex: number;
  slot: BandSlot;
  type: HeaderFooterType;
}
export const BAND_DEFAULT_DISTANCE = 48;

type HeaderFooterAction = "page" | "title" | "even" | BandSlot
  | { kind: "link" } | { kind: "distance"; pixels: number };

interface Snap {
  sections: Section[];
  sectionStates: Array<{ index: number; state: Section }>;
  evenAndOdd: boolean;
  paragraphs?: { story: Document; value: Paragraph[] };
  focus: StoryRef;
}

export interface HeaderFooterHost extends EditContext {
  bodyDocument(): Document | null;
  reloadBands(): void;
  activeBandFocus?(): StoryRef | undefined;
}

export class HeaderFooterCommand implements EditCommand {
  private before?: Snap;
  private after?: Snap;
  private target?: BandTarget;

  constructor(
    private readonly host: HeaderFooterHost,
    private readonly action: HeaderFooterAction,
    target?: BandTarget,
    private readonly pageInSection?: number,
  ) {
    this.target = target;
  }

  do(): void {
    const document = this.host.bodyDocument();
    if (!document) return;
    const target = this.target ??= actionTarget(this.host.selection.caret(), this.action);
    if (this.after) {
      restore(document, this.after);
    } else {
      const previous = this.host.selection.caret()?.story ?? { slot: "body" };
      this.before = this.capture(document, target, previous);
      this.apply(document, target);
      const focus = this.pageInSection != null ? bandRef(target) :
        this.action === "title" || this.action === "even" ||
        typeof this.action !== "string" && this.action.kind === "distance" ? previous : bandRef(target);
      this.after = this.capture(document, target, focus);
    }
    this.finish(this.after.focus);
  }

  undo(): void {
    const document = this.host.bodyDocument();
    if (!document || !this.before || !this.target) return;
    restore(document, this.before);
    this.finish(this.before.focus);
  }

  private capture(document: Document, target: BandTarget, focus: StoryRef): Snap {
    const section = document.sections[target.sectionIndex];
    const story = section && bandMap(section, target.slot).get(target.type);
    const indices = typeof this.action !== "string" && this.action.kind === "link" && target.sectionIndex > 0
      ? [0, target.sectionIndex] : [target.sectionIndex];
    return {
      sections: document.sections.slice(),
      sectionStates: indices.flatMap((index) => {
        const source = document.sections[index];
        return source ? [{ index, state: copySection(source) }] : [];
      }),
      evenAndOdd: document.evenAndOddHeaders,
      paragraphs: this.action === "page" && story ? { story, value: story.paragraphs.toArray() } : undefined,
      focus,
    };
  }

  private apply(document: Document, target: BandTarget): void {
    const { sectionIndex, slot, type } = target;
    while (document.sections.length <= sectionIndex) document.sections.push(new Section());
    const section = document.sections[sectionIndex];
    const action = this.action;
    if (action === "title" || action === "even") {
      if (action === "title") section.titlePg = !section.titlePg;
      else document.evenAndOddHeaders = !document.evenAndOddHeaders;
      if (this.pageInSection != null) {
        HeaderFooterResolver.inherit(document);
        const type = HeaderFooterResolver.typeForPage(section, this.pageInSection, document.evenAndOddHeaders);
        const active = { ...target, type };
        if (!hasBandSource(document, active)) ensureBand(document, active);
      }
      return;
    }
    if (typeof action !== "string" && action.kind === "distance") {
      if (slot === "header") section.headerFromEdgePx = action.pixels;
      else section.footerFromEdgePx = action.pixels;
      return;
    }
    const map = bandMap(section, slot);
    const inherited = bandInheritance(section, slot);
    if (typeof action !== "string" && action.kind === "link") {
      if (inherited.has(type) || !map.has(type)) {
        const source = map.get(type);
        map.set(type, source ? copyBandStory(source) : newBand(document, slot));
        inherited.delete(type);
      } else {
        map.delete(type);
        inherited.add(type);
        if (sectionIndex > 0 && !hasBandSource(document, { ...target, sectionIndex: sectionIndex - 1 })) {
          ensureBand(document, { ...target, sectionIndex: 0 });
        }
      }
      return;
    }

    const story = ensureBand(document, target);
    if (action === "header" || action === "footer") return;
    if (story.paragraphs.toArray().some((p) => p.blocks.some((b) => b.field === "PAGE"))) return;
    const blank = story.paragraphs.length === 1 && story.paragraphs.head?.data.blocks.every((b) => !b.text && !b.field && !b.drawing);
    const paragraph = new Paragraph(story.nextParagraphId());
    paragraph.attrs.textAlign = "center";
    paragraph.blocks = [textBlock("第 "), fieldBlock("PAGE"), textBlock(" 页 / 共 "), fieldBlock("NUMPAGES"), textBlock(" 页")];
    if (blank && story.paragraphs.head) story.removeParagraph(story.paragraphs.head.data);
    story.addParagraph(paragraph);
    new WordStreamBuilder().buildStoryOnly(story);
  }

  private finish(focus: StoryRef): void {
    const document = this.host.bodyDocument();
    if (!document) return;
    HeaderFooterResolver.inherit(document);
    this.host.reloadBands();
    const ref = focus.slot === "body" ? focus : this.host.activeBandFocus?.() ?? focus;
    const story = this.host.documentOf(ref);
    const current = this.host.selection.caret();
    const keepPosition = this.action === "title" || this.action === "even" ||
      typeof this.action !== "string" && this.action.kind === "distance";
    if (story && current?.node && keepPosition && storyEquals(current.story, ref)) {
      this.host.afterEdit(new EditImpact(ref, story.kind === "body" ? [] : story.paragraphs.toArray()));
      return;
    }
    const word = story?.words.head;
    const body = this.host.documentOf({ slot: "body" });
    const storyRef = word ? ref : { slot: "body" } as const;
    const caret = word ?? body?.words.head;
    if (caret) this.host.selection.collapse(new CaretPos(storyRef, caret, false));
    this.host.afterEdit(new EditImpact(storyRef, storyRef.slot === "body" ? [] : story?.paragraphs.toArray() ?? []));
  }
}

function copySection(section: Section): Section {
  return Object.assign(new Section(), section, {
    headers: new Map(section.headers), footers: new Map(section.footers),
    inheritedHeaders: new Set(section.inheritedHeaders), inheritedFooters: new Set(section.inheritedFooters),
  });
}

function restore(document: Document, snap: Snap): void {
  document.evenAndOddHeaders = snap.evenAndOdd;
  document.sections = snap.sections.slice();
  for (const { index, state } of snap.sectionStates) Object.assign(document.sections[index], copySection(state));
  if (snap.paragraphs) {
    const { story, value } = snap.paragraphs;
    if (story.paragraphs.length === value.length && story.paragraphs.toArray().every((p, i) => p === value[i])) return;
    story.paragraphs.clear();
    for (const paragraph of value) story.addParagraph(paragraph);
    new WordStreamBuilder().buildStoryOnly(story);
  }
}

function actionTarget(caret: CaretPos | undefined, action: HeaderFooterAction): BandTarget {
  const slot = action === "header" || action === "footer" ? action : undefined;
  if (caret && (caret.story.slot === "header" || caret.story.slot === "footer")) {
    return { sectionIndex: storySection(caret.story), slot: slot ?? caret.story.slot, type: storyKind(caret.story) };
  }
  return { sectionIndex: caret?.node?.data.paragraph?.sectionIndex ?? 0, slot: slot ?? "footer", type: "default" };
}

function bandRef(target: BandTarget): StoryRef {
  return { slot: target.slot, kind: target.type, sectionIndex: target.sectionIndex };
}

export function bandMap(section: Section, slot: BandSlot): Map<HeaderFooterType, Document> {
  return slot === "header" ? section.headers : section.footers;
}

export function bandInheritance(section: Section, slot: BandSlot): Set<HeaderFooterType> {
  return slot === "header" ? section.inheritedHeaders : section.inheritedFooters;
}

export function hasBandSource(document: Document, target: BandTarget): boolean {
  for (let index = target.sectionIndex; index >= 0; index -= 1) {
    const section = document.sections[index];
    if (section && bandMap(section, target.slot).has(target.type) && !bandInheritance(section, target.slot).has(target.type)) return true;
  }
  return false;
}

function ensureBand(document: Document, target: BandTarget): Document {
  const section = document.sections[target.sectionIndex];
  const map = bandMap(section, target.slot);
  const existing = map.get(target.type);
  if (existing && hasBandSource(document, target)) return existing;
  const story = newBand(document, target.slot);
  bandInheritance(section, target.slot).delete(target.type);
  map.set(target.type, story);
  return story;
}

function newBand(document: Document, slot: BandSlot): Document {
  const story = new Document();
  story.kind = slot;
  story.styles = document.styles;
  story.numbering = document.numbering;
  const paragraph = new Paragraph(1);
  paragraph.addBlock(new Block());
  story.addParagraph(paragraph);
  new WordStreamBuilder().buildStoryOnly(story);
  return story;
}

function textBlock(text: string): Block {
  const block = new Block();
  block.text = text;
  return block;
}

function fieldBlock(field: PageNumberField): Block {
  const block = textBlock("1");
  block.field = field;
  block.startsField = true;
  return block;
}
