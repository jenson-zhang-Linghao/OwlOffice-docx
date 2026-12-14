import { picturePreview } from "../../image/PicturePreview";
import { Document } from "../../../model/document/Document";
import { HeaderFooterResolver } from "../../../layout/page/HeaderFooterResolver";
import { DocxPackage } from "../ooxml/DocxPackage";
import { relsPathFor } from "../ooxml/PartPath";
import { readCitationParts } from "../ooxml/CitationParts";
import { CorePropsParser } from "./CorePropsParser";
import { DocumentParser } from "./DocumentParser";
import { HeaderFooterParser } from "./header-footer/HeaderFooterParser";
import { NumberingParser } from "./NumberingParser";
import { ParseContext, type PendingPictures } from "./ParseContext";
import { RelationshipParser } from "./RelationshipParser";
import { StoryParser } from "./story/StoryParser";
import { ReviewParser } from "./review/ReviewParser";
import { numberNotes } from "../../../model/review/Review";
import { ThemeFonts } from "./ThemeFonts";
import { SettingsParser } from "./SettingsParser";
import { StyleParser } from "./StyleParser";

export class DocxReader {
  private relationships = new RelationshipParser();
  private styles = new StyleParser();
  private numbering = new NumberingParser();
  private story = new StoryParser();
  private documents = new DocumentParser(this.story, new HeaderFooterParser(this.story));
  private settings = new SettingsParser();

  async read(data: ArrayBuffer): Promise<Document> {
    const pack = await DocxPackage.open(data);
    const pending: PendingPictures = new Map();
    const document = this.readPackage(pack, pending);
    // Decode only referenced media, once per part. Limit peak memory to one worker at a time.
    for (const { kind, base64, drawings } of pending.values()) {
      if (drawings.every(d => d.url)) continue;
      try {
        const { display } = await picturePreview(kind, base64);
        for (const drawing of drawings) drawing.url ??= display;
      } catch {
        // Leave the original source intact for the placeholder and DOCX export.
      }
    }
    return document;
  }

  readPackage(pack: DocxPackage, pending?: PendingPictures): Document {
    const root = this.relationships.parse(pack.xml("_rels/.rels"));
    const mainPath = root.byType.get("officeDocument") ?? "word/document.xml";
    const documentXml = pack.xml(mainPath);
    if (!documentXml) {
      throw new Error(`docx 缺少正文部件 ${mainPath}`);
    }
    const relationships = this.relationships.parse(pack.xml(relsPathFor(mainPath)), mainPath);
    const part = (type: string, fallback = `word/${type}.xml`) => relationships.byType.get(type) ?? fallback;
    const ctx = new ParseContext(pack, mainPath);
    ctx.pendingPictures = pending;
    ctx.relationships = relationships.byId;
    const settings = this.settings.parse(pack.xml(part("settings")));
    const themeXml = pack.xml(part("theme", "word/theme/theme1.xml"));
    ctx.themeFonts = themeXml ? new ThemeFonts(themeXml, settings.themeFontLanguage) : undefined;
    ctx.styles = this.styles.parse(pack.xml(part("styles")), ctx.themeFonts);
    ctx.applyDefaults = true;
    ctx.numbering = this.numbering.parse(pack.xml(part("numbering")));
    ctx.storyParser = this.story;
    const document = this.documents.parse(documentXml, ctx);
    document.adjustLineHeightInTable = settings.adjustLineHeightInTable;
    document.compatibilitySettings = settings.compatibilitySettings ?? [];
    document.evenAndOddHeaders = settings.evenAndOddHeaders;
    document.mirrorMargins = settings.mirrorMargins ?? false;
    document.gutterAtTop = settings.gutterAtTop ?? false;
    document.trackRevisions = settings.trackRevisions;
    document.defaultTabStopTwip = settings.defaultTabStopTwip;
    document.decimalSymbol = settings.decimalSymbol;
    document.balanceSpaceWidth = settings.balanceSpaceWidth;
    document.characterSpacingControl = settings.characterSpacingControl;
    document.props = new CorePropsParser().parse(pack.xml(root.byType.get("core-properties") ?? "docProps/core.xml"));
    const citations = readCitationParts(pack);
    document.citationStyle = citations.style;
    document.citationSources = citations.sources;
    const review = new ReviewParser();
    document.comments = review.comments(pack.xml(part("comments")));
    document.footnotes = review.notes(pack.xml(part("footnotes")), "footnote");
    document.endnotes = review.notes(pack.xml(part("endnotes")), "endnote");
    numberNotes(document);
    HeaderFooterResolver.inherit(document);
    return document;
  }
}
