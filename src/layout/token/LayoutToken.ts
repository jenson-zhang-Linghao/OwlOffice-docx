import type { LinkedNode } from "../../model/list/LinkedList";
import type { Word } from "../../model/inline/Word";
import { isClosePunChar } from "../classify/CharClass";

export type TokenKind =
  | "cjk"
  | "latin"
  | "number"
  | "punct"
  | "space"
  | "break"
  | "drawing"
  | "table"
  | "page"
  | "other";

export class LayoutToken {
  kind: TokenKind = "other";
  start: LinkedNode<Word>;
  length = 1;
  width = 0;
  canOverflow = false;
  canCompress = false;
  glueNext = false;

  constructor(start: LinkedNode<Word>) {
    this.start = start;
  }

  lastNode(): LinkedNode<Word> {
    let node = this.start;
    for (let i = 1; i < this.length; i += 1) {
      if (!node.next) {
        break;
      }
      node = node.next;
    }
    return node;
  }
}

/** A mid-paragraph closing mark may hang after a full character, but do not
 * also compress earlier punctuation to pull that character onto the line. */
export function keepClosingMark(tokens: LayoutToken[], index: number, room: number): boolean {
  const token = tokens[index];
  return !tokens[index + 1]?.canOverflow ||
    (token.kind === "cjk" && token.width > room + 1e-6 && tokens[index + 2]?.kind !== "break");
}

/** 将必须同侧的标记作为一个断行候选。 */
export function gluedLastIndex(tokens: LayoutToken[], index: number, keepClosing = false): number {
  let cursor = index;
  for (let hop = 0; hop < 3; hop += 1) {
    const current = tokens[cursor];
    const next = tokens[cursor + 1];
    if (!current || !next || next.kind === "break" || next.kind === "page" || next.kind === "table") {
      break;
    }
    const closing = keepClosing && next.kind === "punct" && isClosePunChar(next.start.data.char);
    if (!current.glueNext && !closing) {
      break;
    }
    cursor += 1;
  }
  return cursor;
}

export function gluedWidth(tokens: LayoutToken[], index: number, last = gluedLastIndex(tokens, index), trimEnd = false): number {
  let width = 0;
  for (let i = index; i <= last; i += 1) {
    width += tokens[i]?.width ?? 0;
  }
  // 试排到行末时，下一字尚未进入本行。只有两字同时落在本行才计入它们之间的间距。
  return trimEnd ? width - tokens[last].lastNode().data.spacingAfter : width;
}
