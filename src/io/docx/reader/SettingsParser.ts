import type { CharacterSpacingControl } from "../../../model/document/Document";
import { parseNumber } from "../../../shared/units";
import { attr, descendants, parseXml } from "../ooxml/XmlQuery";

export interface SettingsFlags {
  adjustLineHeightInTable: boolean;
  evenAndOddHeaders: boolean;
  trackRevisions: boolean;
  defaultTabStopTwip?: number;
  characterSpacingControl?: CharacterSpacingControl;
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
    return {
      adjustLineHeightInTable: this.onOff(descendants(doc.documentElement, "w:adjustLineHeightInTable")[0]),
      evenAndOddHeaders: this.onOff(descendants(doc.documentElement, "w:evenAndOddHeaders")[0]),
      trackRevisions: this.onOff(descendants(doc.documentElement, "w:trackRevisions")[0]),
      characterSpacingControl,
      defaultTabStopTwip: parseNumber(attr(descendants(doc.documentElement, "w:defaultTabStop")[0], "w:val")),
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
