import type { Block } from "../model/block/Block";
import type { HeaderFooterType } from "../model/document/DocumentKind";
import type { TableCell } from "../model/table/Table";

export type StoryRef =
  | { slot: "body" }
  | { slot: "header"; kind?: HeaderFooterType; sectionIndex?: number }
  | { slot: "footer"; kind?: HeaderFooterType; sectionIndex?: number }
  // Visual copy of a repeated header. All copies share the same story and history.
  | { slot: "cell"; cell: TableCell; headerCopy?: number }
  | { slot: "textbox"; block: Block };

export function isVerticalTextStory(story: StoryRef): boolean {
  return story.slot === "cell" ? !!story.cell.textDirection
    : story.slot === "textbox" && story.block.drawing?.shape?.textDirection === "vertical";
}

export function storyKind(story: StoryRef): HeaderFooterType {
  if (story.slot === "header" || story.slot === "footer") {
    return story.kind ?? "default";
  }
  return "default";
}

export function storySection(story: StoryRef): number {
  if (story.slot === "header" || story.slot === "footer") {
    return story.sectionIndex ?? 0;
  }
  return 0;
}

export function storyEquals(a: StoryRef, b: StoryRef): boolean {
  if (a.slot !== b.slot) {
    return false;
  }
  if (a.slot === "cell" && b.slot === "cell") {
    return a.cell === b.cell;
  }
  if (a.slot === "textbox" && b.slot === "textbox") {
    return a.block === b.block;
  }
  if ((a.slot === "header" || a.slot === "footer") && (b.slot === "header" || b.slot === "footer")) {
    return storyKind(a) === storyKind(b) && storySection(a) === storySection(b);
  }
  return true;
}
