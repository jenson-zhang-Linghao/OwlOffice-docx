import { imageContentType } from "../../ImageFormat";
import type { Document } from "../../../model/document/Document";
import type { HeaderFooterType } from "../../../model/document/DocumentKind";
import type { Section } from "../../../model/document/Section";
import type { NumberingLevel } from "../../../model/style/Numbering";
import type { StyleSheet } from "../../../model/style/StyleSheet";
import { pxToTwip } from "../../../shared/units";
import { DocxPackage } from "../ooxml/DocxPackage";
import { CITATION_PROPS_OVERRIDE, CITATION_REL, writeCitationParts } from "../ooxml/CitationParts";
import { escapeXml } from "../ooxml/XmlEscape";
import { paragraphIndentXml, paragraphPropertiesXml } from "./paragraph/ParagraphPropertiesWriter";
import { PartAssets, type WrittenRel } from "./package/PartAssets";
import { CORE_PROPS_OVERRIDE, corePropsXml, rootRelsXml, stylesXml, wrapDocumentXml, wrapStoryXml } from "./package/DefaultParts";
import { RunSerializer } from "./run/RunSerializer";
import { commentsXml, notesXml } from "./review/ReviewSerializer";
import { StorySerializer } from "./story/StorySerializer";
import { tableBordersXml, tableInsetsXml } from "./table/TableSerializer";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const HEADER_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
const FOOTER_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
const HEADER_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const FOOTER_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
const COMMENTS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const FOOTNOTES_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";
const ENDNOTES_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes";
const COMMENTS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
const FOOTNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";
const ENDNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml";

interface StoryPart {
  sectionIndex: number;
  kind: "header" | "footer";
  type: HeaderFooterType;
  path: string;
  xml: string;
  assets: PartAssets;
  relId?: string;
}

export class DocxWriter {
  private readonly runs = new RunSerializer();

  async write(document: Document): Promise<ArrayBuffer> {
    const imageSeq = { n: 1 };
    const relSeq = { n: 1 };
    const stylesId = nextId(relSeq);
    const numbering = document.numbering.entries();
    const numberingId = numbering.length ? nextId(relSeq) : undefined;
    const customTab = document.defaultTabStopTwip != null && document.defaultTabStopTwip !== 720;
    const settingsId =
      document.evenAndOddHeaders || document.mirrorMargins || document.gutterAtTop || document.adjustLineHeightInTable || document.trackRevisions || customTab ||
        document.balanceSpaceWidth || document.characterSpacingControl !== undefined || document.compatibilitySettings.length > 0 || document.decimalSymbol !== undefined
        ? nextId(relSeq) : undefined;
    const commentsId = document.comments.length ? nextId(relSeq) : undefined;
    const footnotesId = document.footnotes.length ? nextId(relSeq) : undefined;
    const endnotesId = document.endnotes.length ? nextId(relSeq) : undefined;
    const citationsId = document.citationSources.length || document.citationStyle !== "APA" ? nextId(relSeq) : undefined;

    const bands = this.collectBands(document, imageSeq);
    const relByPath = new Map<string, string>();
    for (const part of bands) {
      const existing = relByPath.get(part.path);
      if (existing) {
        part.relId = existing;
        continue;
      }
      const id = nextId(relSeq);
      part.relId = id;
      relByPath.set(part.path, id);
    }

    const bodyAssets = new PartAssets(relSeq, imageSeq);
    const lastIndex = Math.max(0, document.sections.length - 1);
    const body = new StorySerializer(bodyAssets).serializeBody(document, (paragraph) => {
      if (!paragraph.attrs.endsSection || paragraph.sectionIndex >= lastIndex) {
        return "";
      }
      const section = document.sections[paragraph.sectionIndex];
      return section ? this.sectPr(section, bands.filter((part) => part.sectionIndex === paragraph.sectionIndex)) : "";
    });
    const tail = document.sections.length ? bands.filter((part) => part.sectionIndex === lastIndex) : bands;
    const pack = new DocxPackage();
    const coreProps = corePropsXml(document.props);
    pack.setXml(
      "[Content_Types].xml",
      this.contentTypes(bands, bodyAssets, !!numberingId, !!settingsId, !!commentsId, !!footnotesId, !!endnotesId, !!citationsId, !!coreProps),
    );
    pack.setXml("_rels/.rels", rootRelsXml(!!coreProps));
    if (coreProps) pack.setXml("docProps/core.xml", coreProps);
    pack.setXml("word/document.xml", wrapDocumentXml(body, this.sectPr(document.lastSection(), tail)));
    const extra = [...bodyAssets.rels];
    if (commentsId) {
      extra.push({ id: commentsId, type: COMMENTS_TYPE, target: "comments.xml" });
    }
    if (footnotesId) {
      extra.push({ id: footnotesId, type: FOOTNOTES_TYPE, target: "footnotes.xml" });
    }
    if (endnotesId) {
      extra.push({ id: endnotesId, type: ENDNOTES_TYPE, target: "endnotes.xml" });
      pack.setXml("word/endnotes.xml", notesXml(document.endnotes, "endnote"));
    }
    if (citationsId) {
      extra.push({ id: citationsId, ...CITATION_REL });
      writeCitationParts(pack, document.citationStyle, document.citationSources);
    }
    pack.setXml("word/_rels/document.xml.rels", this.documentRels(stylesId, numberingId, settingsId, bands, extra));
    pack.setXml("word/styles.xml", this.styles(document.styles));
    if (numberingId) {
      pack.setXml("word/numbering.xml", this.numberingXml(numbering));
    }
    if (settingsId) {
      pack.setXml("word/settings.xml", this.settingsXml(document));
    }
    if (commentsId) {
      pack.setXml("word/comments.xml", commentsXml(document.comments));
    }
    if (footnotesId) {
      pack.setXml("word/footnotes.xml", notesXml(document.footnotes, "footnote"));
    }
    const written = new Set<string>();
    for (const part of bands) {
      if (written.has(part.path)) {
        continue;
      }
      written.add(part.path);
      pack.setXml(part.path, part.xml);
      if (part.assets.rels.length) {
        pack.setXml(relsPath(part.path), relsXml(part.assets.rels));
      }
      this.putAssets(pack, part.assets);
    }
    this.putAssets(pack, bodyAssets);
    return pack.generate();
  }

  private collectBands(document: Document, imageSeq: { n: number }): StoryPart[] {
    const parts: StoryPart[] = [];
    const seen = new Map<Document, { path: string; xml: string; assets: PartAssets }>();
    let headerCount = 0;
    let footerCount = 0;
    const take = (sectionIndex: number, kind: "header" | "footer", type: HeaderFooterType, story: Document | undefined) => {
      if (!story) {
        return;
      }
      const cached = seen.get(story);
      if (cached) {
        parts.push({ sectionIndex, kind, type, path: cached.path, xml: cached.xml, assets: cached.assets });
        return;
      }
      const assets = new PartAssets({ n: 1 }, imageSeq);
      const body = new StorySerializer(assets).serializeBody(story);
      const index = kind === "header" ? ++headerCount : ++footerCount;
      const path = `word/${kind}${index}.xml`;
      const xml = wrapStoryXml(kind === "header" ? "w:hdr" : "w:ftr", body);
      seen.set(story, { path, xml, assets });
      parts.push({ sectionIndex, kind, type, path, xml, assets });
    };
    document.sections.forEach((section, sectionIndex) => {
      for (const type of ["default", "first", "even"] as const) {
        if (!section.inheritedHeaders.has(type)) take(sectionIndex, "header", type, section.headers.get(type));
        if (!section.inheritedFooters.has(type)) take(sectionIndex, "footer", type, section.footers.get(type));
      }
    });
    return parts;
  }

  private sectPr(section: Section | undefined, bands: StoryPart[]): string {
    const refs = bands
      .map((part) => {
        const tag = part.kind === "header" ? "w:headerReference" : "w:footerReference";
        return `<${tag} w:type="${part.type}" r:id="${part.relId}"/>`;
      })
      .join("");
    const width = section?.pageWidthPx != null ? pxToTwip(section.pageWidthPx) : 11906;
    const height = section?.pageHeightPx != null ? pxToTwip(section.pageHeightPx) : 16838;
    const top = section?.topMarginPx != null ? pxToTwip(section.topMarginPx) : 1440;
    const right = section?.rightMarginPx != null ? pxToTwip(section.rightMarginPx) : 1440;
    const bottom = section?.bottomMarginPx != null ? pxToTwip(section.bottomMarginPx) : 1440;
    const left = section?.leftMarginPx != null ? pxToTwip(section.leftMarginPx) : 1440;
    const header = section?.headerFromEdgePx != null ? pxToTwip(section.headerFromEdgePx) : 720;
    const footer = section?.footerFromEdgePx != null ? pxToTwip(section.footerFromEdgePx) : 720;
    const gutter = pxToTwip(section?.gutterPx ?? 0);
    const rtlGutter = section?.rtlGutter ? "<w:rtlGutter/>" : "";
    const title = section?.titlePg ? "<w:titlePg/>" : "";
    const grid = this.docGrid(section);
    const direction = section?.orientation ?? (width > height ? "landscape" : undefined);
    const orient = direction ? ` w:orient="${direction}"` : "";
    const breakType = section?.breakType && section.breakType !== "nextPage" ? `<w:type w:val="${section.breakType}"/>` : "";
    const numbering = pageNumTypeXml(section);
    return `<w:sectPr>${refs}${breakType}<w:pgSz w:w="${width}" w:h="${height}"${orient}/><w:pgMar w:top="${top}" w:right="${right}" w:bottom="${bottom}" w:left="${left}" w:header="${header}" w:footer="${footer}" w:gutter="${gutter}"/>${numbering}${this.columns(section?.columns)}${title}${rtlGutter}${grid}</w:sectPr>`;
  }

  private columns(cols: Section["columns"]): string {
    if (!cols) return "";
    const attr = (name: string, value?: number | boolean) =>
      value == null ? "" : ` w:${name}="${Number(value)}"`;
    const length = (name: string, px?: number) => attr(name, px == null ? undefined : pxToTwip(px));
    const settings = attr("num", cols.count) + attr("equalWidth", cols.equalWidth) +
      attr("sep", cols.separator) + length("space", cols.spacingPx);
    const items = cols.items.map(col => `<w:col${length("w", col.widthPx)}${length("space", col.spacingPx)}/>`).join("");
    return `<w:cols${settings}>${items}</w:cols>`;
  }

  private docGrid(section: Section | undefined): string {
    if (!section?.docGridType && section?.linePitchPx == null && section?.gridCharSpace == null) {
      return "";
    }
    const type = section.docGridType ? ` w:type="${escapeXml(section.docGridType)}"` : "";
    const pitch = section.linePitchPx != null ? ` w:linePitch="${pxToTwip(section.linePitchPx)}"` : "";
    const chars = section.gridCharSpace == null ? "" : ` w:charSpace="${section.gridCharSpace}"`;
    return `<w:docGrid${type}${pitch}${chars}/>`;
  }

  private documentRels(
    stylesId: string,
    numberingId: string | undefined,
    settingsId: string | undefined,
    bands: StoryPart[],
    images: WrittenRel[],
  ): string {
    const rels: WrittenRel[] = [
      {
        id: stylesId,
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
        target: "styles.xml",
      },
    ];
    if (numberingId) {
      rels.push({
        id: numberingId,
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
        target: "numbering.xml",
      });
    }
    if (settingsId) {
      rels.push({
        id: settingsId,
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings",
        target: "settings.xml",
      });
    }
    const seen = new Set<string>();
    for (const part of bands) {
      if (!part.relId || seen.has(part.path)) {
        continue;
      }
      seen.add(part.path);
      rels.push({
        id: part.relId,
        type: part.kind === "header" ? HEADER_TYPE : FOOTER_TYPE,
        target: part.path.replace(/^word\//, ""),
      });
    }
    rels.push(...images);
    return relsXml(rels);
  }

  private contentTypes(
    bands: StoryPart[],
    bodyAssets: PartAssets,
    numbering: boolean,
    settings: boolean,
    comments: boolean,
    footnotes: boolean,
    endnotes: boolean,
    citations: boolean,
    hasCoreProps: boolean,
  ): string {
    const defaults = new Map<string, string>([
      ["rels", "application/vnd.openxmlformats-package.relationships+xml"],
      ["xml", "application/xml"],
    ]);
    const assets = new Set([bodyAssets, ...bands.map((part) => part.assets)]);
    for (const part of assets) {
      for (const image of part.images) {
        defaults.set(image.ext, imageContentType(image.ext));
      }
    }
    const defaultXml = [...defaults]
      .map(([ext, type]) => `<Default Extension="${ext}" ContentType="${type}"/>`)
      .join("");
    const overrides = [
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>`,
      `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>`,
    ];
    if (hasCoreProps) overrides.push(CORE_PROPS_OVERRIDE);
    for (const part of assets) {
      for (const object of part.objects) {
        overrides.push(`<Override PartName="/${object.path}" ContentType="${escapeXml(object.contentType)}"/>`);
      }
    }
    if (numbering) {
      overrides.push(
        `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>`,
      );
    }
    if (settings) {
      overrides.push(
        `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`,
      );
    }
    if (comments) {
      overrides.push(`<Override PartName="/word/comments.xml" ContentType="${COMMENTS_CT}"/>`);
    }
    if (footnotes) {
      overrides.push(`<Override PartName="/word/footnotes.xml" ContentType="${FOOTNOTES_CT}"/>`);
    }
    if (endnotes) overrides.push(`<Override PartName="/word/endnotes.xml" ContentType="${ENDNOTES_CT}"/>`);
    if (citations) overrides.push(CITATION_PROPS_OVERRIDE);
    const seen = new Set<string>();
    for (const part of bands) {
      if (seen.has(part.path)) {
        continue;
      }
      seen.add(part.path);
      const content = part.kind === "header" ? HEADER_CT : FOOTER_CT;
      overrides.push(`<Override PartName="/${part.path}" ContentType="${content}"/>`);
    }
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaultXml}${overrides.join("")}</Types>`;
  }

  private styles(sheet: StyleSheet): string {
    const definitions = sheet.list();
    const runDefaults = this.runs.propertiesOf(sheet.docDefaultRun);
    const paragraphDefaults = paragraphPropertiesXml(sheet.docDefaults, true);
    if (!definitions.length && !runDefaults && !paragraphDefaults) {
      return stylesXml();
    }
    let defaultId = sheet.defaultParagraphStyleId;
    const normal = sheet.get("Normal");
    if (!defaultId && !normal) {
      defaultId = "Normal";
      definitions.unshift({ type: "paragraph", styleId: defaultId, name: "Normal" });
    }
    const body = definitions
      .map((style) => {
        const type = escapeXml(style.type || "paragraph");
        const based = style.basedOn ? `<w:basedOn w:val="${escapeXml(style.basedOn)}"/>` : "";
        const pPr = paragraphPropertiesXml(style.paragraphAttrs ?? {}, true);
        const rPr = this.runs.propertiesOf(style.runStyle);
        const tblMar = tableInsetsXml("w:tblCellMar", style.tableCellMargin);
        const tblBorders = tableBordersXml(style.tableBorders, "w:tblBorders");
        const tblPr = tblMar || tblBorders ? `<w:tblPr>${tblMar}${tblBorders}</w:tblPr>` : "";
        const name = escapeXml(style.name || style.styleId);
        const isDefault =
          (style.type === "table" ? style.styleId === sheet.defaultTableStyleId : style.styleId === defaultId)
            ? ' w:default="1"'
            : "";
        return `<w:style w:type="${type}"${isDefault} w:styleId="${escapeXml(style.styleId)}"><w:name w:val="${name}"/>${based}${pPr}${rPr}${tblPr}</w:style>`;
      })
      .join("");
    const defaultRun = runDefaults
      || '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>';
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${W_NS}">
  <w:docDefaults>
    <w:rPrDefault>${defaultRun}</w:rPrDefault>
    <w:pPrDefault>${paragraphDefaults}</w:pPrDefault>
  </w:docDefaults>
  ${body}
</w:styles>`;
  }

  private numberingXml(entries: { numId: string; ilvl: string; level: NumberingLevel }[]): string {
    const byNum = new Map<string, { ilvl: string; level: NumberingLevel }[]>();
    for (const entry of entries) {
      const list = byNum.get(entry.numId) ?? [];
      list.push({ ilvl: entry.ilvl, level: entry.level });
      byNum.set(entry.numId, list);
    }
    const abstracts: string[] = [];
    const nums: string[] = [];
    let abstractId = 0;
    for (const [numId, levels] of byNum) {
      const lvls = levels
        .map((item) => {
          const jc = item.level.lvlJc ? `<w:lvlJc w:val="${escapeXml(item.level.lvlJc)}"/>` : "";
          const legal = item.level.legal ? "<w:isLgl/>" : "";
          const suff = item.level.suff ? `<w:suff w:val="${escapeXml(item.level.suff)}"/>` : "";
          const font = item.level.font
            ? `<w:rPr><w:rFonts w:ascii="${escapeXml(item.level.font)}" w:hAnsi="${escapeXml(item.level.font)}"/></w:rPr>`
            : "";
          const ind = paragraphIndentXml({
            leftTwip: item.level.leftTwip,
            leftChars: item.level.leftChars,
            rightTwip: item.level.rightTwip,
            rightChars: item.level.rightChars,
            firstLineTwip: item.level.firstLineTwip,
            firstLineChars: item.level.firstLineChars,
            hangingTwip: item.level.hangingTwip,
            hangingChars: item.level.hangingChars,
          });
          const pPr = ind ? `<w:pPr>${ind}</w:pPr>` : "";
          return `<w:lvl w:ilvl="${escapeXml(item.ilvl)}"><w:start w:val="${item.level.start}"/>${legal}<w:numFmt w:val="${escapeXml(item.level.numFmt)}"/><w:lvlText w:val="${escapeXml(item.level.lvlText)}"/>${jc}${suff}${pPr}${font}</w:lvl>`;
        })
        .join("");
      abstracts.push(`<w:abstractNum w:abstractNumId="${abstractId}">${lvls}</w:abstractNum>`);
      nums.push(`<w:num w:numId="${escapeXml(numId)}"><w:abstractNumId w:val="${abstractId}"/></w:num>`);
      abstractId += 1;
    }
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="${W_NS}">${abstracts.join("")}${nums.join("")}</w:numbering>`;
  }

  private settingsXml(document: Document): string {
    const { evenAndOddHeaders, adjustLineHeightInTable, trackRevisions, defaultTabStopTwip, characterSpacingControl } = document;
    const tab =
      defaultTabStopTwip != null && defaultTabStopTwip !== 720
        ? `<w:defaultTabStop w:val="${Math.round(defaultTabStopTwip)}"/>`
        : "";
    const compat = [
      document.balanceSpaceWidth ? "<w:balanceSingleByteDoubleByteWidth/>" : "",
      adjustLineHeightInTable ? "<w:adjustLineHeightInTable/>" : "",
      ...document.compatibilitySettings.map(({ name, uri, value }) =>
        `<w:compatSetting w:name="${escapeXml(name)}" w:uri="${escapeXml(uri)}" w:val="${escapeXml(value)}"/>`),
    ].join("");
    const flags = [
      document.mirrorMargins ? "<w:mirrorMargins/>" : "",
      document.gutterAtTop ? "<w:gutterAtTop/>" : "",
      trackRevisions ? "<w:trackRevisions/>" : "",
      tab,
      evenAndOddHeaders ? "<w:evenAndOddHeaders/>" : "",
      characterSpacingControl ? `<w:characterSpacingControl w:val="${characterSpacingControl}"/>` : "",
      compat ? `<w:compat>${compat}</w:compat>` : "",
      document.decimalSymbol ? `<w:decimalSymbol w:val="${escapeXml(document.decimalSymbol)}"/>` : "",
    ].join("");
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W_NS}">${flags}</w:settings>`;
  }

  private putAssets(pack: DocxPackage, assets: PartAssets): void {
    for (const entry of [...assets.images, ...assets.objects]) {
      pack.setMedia(entry.path, entry.base64);
    }
  }
}

function pageNumTypeXml(section: Section | undefined): string {
  if (!section || (section.pageNumFmt == null && section.pageNumStart == null)) {
    return "";
  }
  const fmt = section.pageNumFmt ? ` w:fmt="${escapeXml(section.pageNumFmt)}"` : "";
  const start = section.pageNumStart != null ? ` w:start="${section.pageNumStart}"` : "";
  return `<w:pgNumType${fmt}${start}/>`;
}

function nextId(seq: { n: number }): string {
  const id = `rId${seq.n}`;
  seq.n += 1;
  return id;
}

function relsXml(rels: WrittenRel[]): string {
  const body = rels
    .map((rel) => {
      const mode = rel.external ? ` TargetMode="External"` : "";
      return `<Relationship Id="${rel.id}" Type="${rel.type}" Target="${escapeXml(rel.target)}"${mode}/>`;
    })
    .join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${REL_NS}">${body}</Relationships>`;
}

function relsPath(partPath: string): string {
  const slash = partPath.lastIndexOf("/");
  const dir = partPath.slice(0, slash);
  const name = partPath.slice(slash + 1);
  return `${dir}/_rels/${name}.rels`;
}
