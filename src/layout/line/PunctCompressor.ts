import type { CharacterSpacingControl, Document } from "../../model/document/Document";
import { flagOff } from "../../model/style/ParagraphAttrs";
import { isClosePunChar, isFullPunChar, isOpenPunChar } from "../classify/CharClass";
import { FULL_PUN_RATIO_HARD, FULL_PUN_RATIO_SOFT } from "../LayoutConstants";
import { fontSizeOf, glyphSizeOf } from "../measure/FontSpec";
import { Line } from "../../model/line/Line";
import type { LayoutToken } from "../token/LayoutToken";
import type { Word } from "../../model/inline/Word";

export type PunctuationMode = "off" | "body" | "cell";

export function punctuationMode(document: Document, spacing?: CharacterSpacingControl): PunctuationMode {
  if (!spacing || spacing === "doNotCompress") return "off";
  return document.fitDocxCellPunctuation ? "cell" : "body";
}

/** 行尾放不下时，压缩行内全角标点。只改 kernedWidth。 */
export class PunctCompressor {
  tryCompress(line: Line, need: number, kinsoku = true, pending?: LayoutToken[], mode: PunctuationMode = "off"): boolean {
    if (need <= 0) {
      return true;
    }
    if (pending) {
      return this.fitDocxLine(line, need, pending, mode === "body");
    }
    if (!kinsoku) {
      return false;
    }
    const soft = this.savedIf(line, FULL_PUN_RATIO_SOFT);
    if (soft >= need) {
      this.apply(line, FULL_PUN_RATIO_SOFT);
      return true;
    }
    const hard = this.savedIf(line, FULL_PUN_RATIO_HARD);
    if (hard >= need) {
      this.apply(line, FULL_PUN_RATIO_HARD);
      return true;
    }
    if (soft > 0) {
      this.apply(line, FULL_PUN_RATIO_SOFT);
    }
    return false;
  }

  /** 只在下一段确实能放进本行时，挪用足够的标点留白。 */
  private fitDocxLine(line: Line, need: number, pending: LayoutToken[], body: boolean): boolean {
    const marks: { word: Word; remaining: number; group: Line | LayoutToken }[] = [];
    let available = 0;
    let used = 0;
    // 独立标点通常最多挪出半个字位。成串标点之间还有可以收紧的空白。
    const first = pending[0];
    let limit = body && (first.kind === "number" || first.kind === "latin") ? first.width / 2 : 0;
    let adjacent = 0;
    for (const group of [line, ...pending]) {
      let node = "start" in group ? group.start : group.startNode;
      for (let i = 0; i < group.length && node; i += 1, node = node.next) {
        const word = node.data;
        if (word.punctuationFitRoom <= 0 || (body && group === line && i === 0)) {
          continue;
        }
        const consumed = Math.max(0, word.width + word.spacingAfter - word.kernedWidth);
        const remaining = Math.max(0, word.punctuationFitRoom - consumed);
        if (body) {
          const next = group === pending.at(-1) && i === group.length - 1 ? undefined : node.next?.data;
          const prev = node.pre?.data;
          const closes = isClosePunChar(word.char) && next?.punctuationFitRoom &&
            (isClosePunChar(next.char) || isOpenPunChar(next.char));
          const opens = isOpenPunChar(word.char) && prev?.punctuationFitRoom && isClosePunChar(prev.char);
          if (closes || opens) adjacent += word.punctuationFitRoom;
        }
        marks.push({ word, remaining, group });
        available += remaining;
        used += consumed;
        limit = Math.max(limit, glyphSizeOf(word.getStyle()) / 2);
      }
    }
    // 段尾只剩一个汉字（可带尾标点）时，最多借一个字位，仍受实际留白限制。
    if (body && first.kind === "cjk" && pending.length === 1 && marks.length > 1) {
      const tail = first.start.next;
      const hanging = tail && isClosePunChar(tail.data.char) && tail.next?.data.isEnterChar() &&
        !flagOff(line.paragraph?.attrs.overflowPunct) && !line.overflowPun;
      if (tail?.data.isEnterChar() || hanging) {
        limit = Math.max(limit, glyphSizeOf(first.start.data.getStyle()));
      }
    }
    if (need > Math.min(available, limit + adjacent - used) || available <= 0) {
      return false;
    }
    for (const { word, remaining, group } of marks) {
      const reduction = need * (remaining / available);
      word.kernedWidth -= reduction;
      group.width -= reduction;
    }
    return true;
  }

  private savedIf(line: Line, ratio: number): number {
    let saved = 0;
    this.eachFullPun(line, (word) => {
      const target = fontSizeOf(word.getStyle()) * ratio;
      saved += Math.max(0, word.kernedWidth - word.spacingAfter - target);
    });
    return saved;
  }

  private apply(line: Line, ratio: number): void {
    this.eachFullPun(line, (word) => {
      word.kernedWidth = Math.min(word.kernedWidth, fontSizeOf(word.getStyle()) * ratio + word.spacingAfter);
    });
    line.width = this.sumWidth(line);
    line.fullPunCount += 1;
  }

  private eachFullPun(line: Line, visit: (word: import("../../model/inline/Word").Word) => void): void {
    let node = line.startNode;
    for (let i = 0; i < line.length; i += 1) {
      if (!node) {
        break;
      }
      const word = node.data;
      if (word.kind === "text" && word.allowLinePunctuationCompression && isFullPunChar(word.char)) {
        visit(word);
      }
      node = node.next;
    }
  }

  private sumWidth(line: Line): number {
    let width = 0;
    let node = line.startNode;
    for (let i = 0; i < line.length; i += 1) {
      if (!node) {
        break;
      }
      width += node.data.kernedWidth;
      node = node.next;
    }
    return width;
  }
}
