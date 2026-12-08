import type { CharacterSpacingControl, CompatibilitySetting } from "../../../model/document/Document";
import type { FontLanguages } from "./ThemeFonts";
import { readTwips } from "../ooxml/OoxmlUnits";
import { attr, children, descendants, first, parseXml } from "../ooxml/XmlQuery";

export interface SettingsFlags {
  adjustLineHeightInTable: boolean;
  evenAndOddHeaders: boolean;
  trackRevisions: boolean;
  mirrorMargins?: boolean;
  gutterAtTop?: boolean;
  defaultTabStopTwip?: number;
  decimalSymbol?: string;
  balanceSpaceWidth?: boolean;
  characterSpacingControl?: CharacterSpacingControl;
  compatibilitySettings?: CompatibilitySetting[];
  themeFontLanguage?: FontLanguages;
}

export class SettingsParser {
  parse(xml: string | undefined): SettingsFlags {
    if (!xml) {
      return { adjustLineHeightInTable: false, evenAndOddHeaders: false, trackRevisions: false };
    }
    const doc = parseXml(xml);
    const spacing = attr(descendants(doc.documentElement, "w:characterSpacingControl")[0], "w:val");
    const characterSpacingControl =
      spacing === "doNotCompress" || spacing === "compressPunctuation" || spacing === "compressPunctuationAndJapaneseKana"
        ? spacing
        : undefined;
    const compat = first(doc.documentElement, "w:compat");
    const compatibilitySettings = children(compat, "w:compatSetting").flatMap((node) => {
      const name = attr(node, "w:name");
      const uri = attr(node, "w:uri");
      const value = attr(node, "w:val");
      return name && uri && value != null ? [{ name, uri, value }] : [];
    });
    return {
      compatibilitySettings,
      balanceSpaceWidth: this.onOff(first(compat, "w:balanceSingleByteDoubleByteWidth") ?? undefined),
      themeFontLanguage: {
        eastAsia: attr(first(doc.documentElement, "w:themeFontLang"), "w:eastAsia"),
        bidi: attr(first(doc.documentElement, "w:themeFontLang"), "w:bidi"),
      },
      adjustLineHeightInTable: this.onOff(
        first(compat, "w:adjustLineHeightInTable") ??
        first(doc.documentElement, "w:adjustLineHeightInTable") ?? undefined,
      ),
      evenAndOddHeaders: this.onOff(descendants(doc.documentElement, "w:evenAndOddHeaders")[0]),
      mirrorMargins: this.onOff(first(doc.documentElement, "w:mirrorMargins") ?? undefined),
      gutterAtTop: this.onOff(first(doc.documentElement, "w:gutterAtTop") ?? undefined),
      trackRevisions: this.onOff(descendants(doc.documentElement, "w:trackRevisions")[0]),
      characterSpacingControl,
      decimalSymbol: attr(first(doc.documentElement, "w:decimalSymbol"), "w:val") || undefined,
      defaultTabStopTwip: readTwips(attr(descendants(doc.documentElement, "w:defaultTabStop")[0], "w:val")),
    };
  }

  private onOff(flag: Element | undefined): boolean {
    if (!flag) {
      return false;
    }
    const value = attr(flag, "w:val");
    return value == null || value === "1" || value === "on" || value === "true";
  }
}
