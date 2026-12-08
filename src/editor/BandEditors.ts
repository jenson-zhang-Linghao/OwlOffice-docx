import type { Document } from "../model/document/Document";
import type { HeaderFooterType } from "../model/document/DocumentKind";
import type { StoryEditor } from "./StoryEditor";

/** 同一槽位（页眉或页脚）下 first / even / default 各一份编辑器。 */
export class BandEditors {
  private readonly editors = new Map<HeaderFooterType, StoryEditor>();

  constructor(private readonly resolve: (document: Document) => StoryEditor) {}

  load(docs: Map<HeaderFooterType, Document>): void {
    this.dispose();
    for (const [type, document] of docs) this.editors.set(type, this.resolve(document));
  }

  editor(type: HeaderFooterType): StoryEditor | undefined {
    return this.editors.get(type);
  }

  asRecord(): Partial<Record<HeaderFooterType, StoryEditor>> {
    return Object.fromEntries(this.editors);
  }

  extent(type: HeaderFooterType): number {
    const last = this.editor(type)?.lines.at(-1);
    return last ? last.top + last.height : 0;
  }

  maxExtent(first = true, even = true): number {
    return Math.max(this.extent("default"), first ? this.extent("first") : 0, even ? this.extent("even") : 0);
  }

  dispose(): void {
    for (const editor of this.editors.values()) {
      editor.dispose();
    }
    this.editors.clear();
  }
}
