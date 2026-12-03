import { isFullPunChar } from "../classify/CharClass";
import { FULL_PUN_RATIO_HARD, FULL_PUN_RATIO_SOFT } from "../LayoutConstants";
import { fontSizeOf, glyphSizeOf } from "../measure/FontSpec";
import { Line } from "../../model/line/Line";
import type { LayoutToken } from "../token/LayoutToken";
import type { Word } from "../../model/inline/Word";

/** 行尾放不下时，压缩行内全角标点。只改 kernedWidth。 */
export class PunctCompressor {
  tryCompress(line: Line, need: number, kinsoku = true, pending?: LayoutToken[]): boolean {
    if (need <= 0) {
      return true;
    }
    if (pending) {
      return this.fitDocxLine(line, need, pending);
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
  private fitDocxLine(line: Line, need: number, pending: LayoutToken[]): boolean {
    const marks: { word: Word; remaining: number; group: Line | LayoutToken }[] = [];
    let available = 0;
    let used = 0;
    let limit = 0;
    for (const group of [line, ...pending]) {
      let node = "start" in group ? group.start : group.startNode;
      for (let i = 0; i < group.length && node; i += 1, node = node.next) {
        const word = node.data;
        if (word.punctuationFitRoom <= 0) {
          continue;
        }
        const consumed = Math.max(0, word.width + word.spacingAfter - word.kernedWidth);
        const remaining = Math.max(0, word.punctuationFitRoom - consumed);
        marks.push({ word, remaining, group });
        available += remaining;
        used += consumed;
        limit = Math.max(limit, glyphSizeOf(word.getStyle()) / 2);
      }
    }
    if (need > Math.min(available, limit - used) || available <= 0) {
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
