import { attr, children, descendants, first, parseXml } from "../ooxml/XmlQuery";

export interface FontLanguages {
  eastAsia?: string;
  bidi?: string;
}

interface FontCollection {
  latin?: string;
  eastAsia?: string;
  bidi?: string;
  scripts: Map<string, string>;
}

export class ThemeFonts {
  private readonly major: FontCollection;
  private readonly minor: FontCollection;

  constructor(xml: string, private readonly languages: FontLanguages = {}) {
    const scheme = descendants(parseXml(xml), "a:fontScheme")[0] ?? null;
    this.major = collection(first(scheme, "a:majorFont"));
    this.minor = collection(first(scheme, "a:minorFont"));
  }

  resolve(token: string | undefined, local: FontLanguages): string | undefined {
    const match = /^(major|minor)(Ascii|HAnsi|EastAsia|Bidi)$/.exec(token ?? "");
    if (!match) return undefined;
    const fonts = match[1] === "major" ? this.major : this.minor;
    if (match[2] === "EastAsia" || match[2] === "Bidi") {
      const slot = match[2] === "EastAsia" ? "eastAsia" : "bidi";
      const script = scriptOf(local[slot] ?? this.languages[slot]);
      return (script ? fonts.scripts.get(script) : undefined) || fonts[slot] || fonts.latin;
    }
    return fonts.latin;
  }
}

function collection(node: Element | null): FontCollection {
  const scripts = new Map<string, string>();
  for (const font of children(node, "a:font")) {
    const script = attr(font, "script");
    const face = attr(font, "typeface");
    if (script && face) scripts.set(script, face);
  }
  return {
    latin: attr(first(node, "a:latin"), "typeface") || undefined,
    eastAsia: attr(first(node, "a:ea"), "typeface") || undefined,
    bidi: attr(first(node, "a:cs"), "typeface") || undefined,
    scripts,
  };
}

function scriptOf(language: string | undefined): string | undefined {
  const [lang, ...qualifiers] = language?.toLowerCase().split("-") ?? [];
  const explicit = qualifiers.find((part) => /^[a-z]{4}$/.test(part));
  if (explicit) return explicit[0].toUpperCase() + explicit.slice(1);
  switch (lang) {
    case "zh": return qualifiers.some((part) => ["tw", "hk", "mo"].includes(part)) ? "Hant" : "Hans";
    case "ja": return "Jpan";
    case "ko": return "Hang";
    case "ar":
    case "fa":
    case "ur": return "Arab";
    case "he": return "Hebr";
    default: return undefined;
  }
}
