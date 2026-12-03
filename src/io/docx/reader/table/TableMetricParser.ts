import type { TableInsets, TableLength } from "../../../../model/table/Table";
import { twipToPx } from "../../../../shared/units";
import { readTablePercentage, readTwips } from "../../ooxml/OoxmlUnits";
import { attr, first } from "../../ooxml/XmlQuery";

const SIDES = [
  ["top", "w:top", undefined],
  ["left", "w:start", "w:left"],
  ["bottom", "w:bottom", undefined],
  ["right", "w:end", "w:right"],
] as const;

export function readLength(node: Element | null): TableLength | undefined {
  if (!node) {
    return undefined;
  }
  const width = attr(node, "w:w");
  const type = attr(node, "w:type") || "dxa";
  if (type === "auto" || type === "nil") {
    return { type: "auto", value: 0 };
  }
  if (type === "pct") {
    const value = readTablePercentage(width);
    return value === undefined ? undefined : { type: "pct", value };
  }
  const value = type === "dxa" ? readTwips(width) : undefined;
  return value === undefined ? undefined : { type: "dxa", value: twipToPx(value) };
}

/** 边距元素出现时，没写的边按 0。整个元素缺省则交给排版用 Word 默认值。 */
export function readInsets(node: Element | null): TableInsets | undefined {
  if (!node) {
    return undefined;
  }
  return { top: 0, right: 0, bottom: 0, left: 0, ...readInsetOverrides(node) };
}

export function readInsetOverrides(node: Element | null): Partial<TableInsets> | undefined {
  if (!node) {
    return undefined;
  }
  const insets: Partial<TableInsets> = {};
  for (const [side, name, fallback] of SIDES) {
    const value = first(node, name) ?? (fallback ? first(node, fallback) : null);
    const type = attr(value, "w:type") ?? "dxa";
    if (type === "nil") {
      insets[side] = 0;
    } else if (type === "dxa") {
      const raw = readTwips(attr(value, "w:w"));
      if (raw !== undefined) {
        insets[side] = twipToPx(raw);
      }
    }
  }
  return Object.keys(insets).length ? insets : undefined;
}
