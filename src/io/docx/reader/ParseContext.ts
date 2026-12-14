import type { Drawing } from "../../../model/inline/Drawing";
import { Numbering } from "../../../model/style/Numbering";
import { StyleSheet } from "../../../model/style/StyleSheet";
import { DocxPackage } from "../ooxml/DocxPackage";
import { OoxmlUnits } from "../ooxml/OoxmlUnits";
import { relsPathFor } from "../ooxml/PartPath";
import { RelationshipParser } from "./RelationshipParser";
import type { ThemeFonts } from "./ThemeFonts";
import type { StoryParser } from "./story/StoryParser";

export type PendingPictures = Map<string, { kind: string; base64: string; drawings: Drawing[] }>;

export class ParseContext {
  pendingPictures?: PendingPictures;
  relationships = new Map<string, string>();
  styles = new StyleSheet();
  numbering = new Numbering();
  units = new OoxmlUnits();
  titleSerial = new Map<string, number>();
  openCommentIds: string[] = [];
  nextParagraphId = 1;
  storyParser?: StoryParser;
  themeFonts?: ThemeFonts;
  /** 正文段落套用 docDefaults 和默认段落样式。样式表自身的 pPr 不套。 */
  applyDefaults = false;

  constructor(public readonly pack?: DocxPackage, public readonly partPath = "word/document.xml") {}

  nextId(): number {
    const id = this.nextParagraphId;
    this.nextParagraphId += 1;
    return id;
  }

  /**
   * 页眉/页脚等独立 part：共享样式与编号，换自己的 rels，序号隔离。
   * 单元格仍用当前 context（正文流）。
   */
  forkForPart(partPath: string): ParseContext {
    const next = new ParseContext(this.pack, partPath);
    next.pendingPictures = this.pendingPictures;
    next.styles = this.styles;
    next.numbering = this.numbering;
    next.units = this.units;
    next.storyParser = this.storyParser;
    next.themeFonts = this.themeFonts;
    next.applyDefaults = this.applyDefaults;
    const relsXml = this.pack?.xml(relsPathFor(partPath));
    next.relationships = new RelationshipParser().parse(relsXml, partPath).byId;
    return next;
  }
}
