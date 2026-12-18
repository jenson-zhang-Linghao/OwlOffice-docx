import type { DrawingAnchor } from "../../model/inline/Drawing";
import { emuToPx, pxToEmu } from "../../shared/units";

// The first three origins are also the two-bit bx/by values in a Word Spa.
const horizontal = ["margin", "page", "column", "character"];
const vertical = ["margin", "page", "paragraph", "line"];
const hAlign = ["", "left", "center", "right", "inside", "outside"];
const vAlign = ["", "top", "center", "bottom", "inside", "outside"];
const sides = ["both", "left", "right", "largest"] as const;
const wrapping = ["square", "nowrap", "square", "none", "tight", "through"] as const;
const distances = ["distLeft", "distTop", "distRight", "distBottom"] as const;

export function anchorFlags(anchor: DrawingAnchor): number {
  const x = horizontal.indexOf(anchor.leftFrom ?? "");
  const y = vertical.indexOf(anchor.topFrom ?? "");
  const wrap = anchor.behind ? 3 : wrapping.lastIndexOf(anchor.wrapType ?? "none");
  const side = sides.indexOf(anchor.wrapSide ?? "both");
  return ((x === 0 || x === 1 ? x : 2) << 1) | ((y === 0 || y === 1 ? y : 2) << 3) |
    (wrap << 5) | (side << 9) | (anchor.behind ? 0x4000 : 0);
}

/** Additional OfficeArt positioning properties, in increasing property ID order. */
export function anchorProperties(anchor: DrawingAnchor): Map<number, number> {
  const props = new Map<number, number>();
  distances.forEach((key, i) => {
    if (anchor[key] != null) props.set(0x384 + i, pxToEmu(anchor[key]));
  });
  const x = horizontal.indexOf(anchor.leftFrom ?? "column");
  const y = vertical.indexOf(anchor.topFrom === "character" ? "line" : anchor.topFrom ?? "paragraph");
  props.set(0x38f, Math.max(0, hAlign.indexOf(anchor.leftAlign ?? "")));
  props.set(0x390, x < 0 ? 2 : x);
  props.set(0x391, Math.max(0, vAlign.indexOf(anchor.topAlign ?? "")));
  props.set(0x392, y < 0 ? 2 : y);
  if (anchor.behind) props.set(0x3bf, 0x00200020); // fUsefBehindDocument, fBehindDocument
  return props;
}

export function readAnchor(flags: number, props: Map<number, number>): DrawingAnchor {
  const wrapType = wrapping[(flags >> 5) & 15];
  const anchor: DrawingAnchor = {
    leftFrom: horizontal[props.get(0x390) ?? -1] ?? horizontal[(flags >> 1) & 3],
    topFrom: vertical[props.get(0x392) ?? -1] ?? vertical[(flags >> 3) & 3],
    leftAlign: hAlign[props.get(0x38f) ?? 0] || undefined,
    topAlign: vAlign[props.get(0x391) ?? 0] || undefined,
    wrapType, wrapSide: sides[(flags >> 9) & 15],
    behind: wrapType === "none" && !!(flags & 0x4000),
  };
  distances.forEach((key, i) => {
    const value = props.get(0x384 + i);
    if (value != null) anchor[key] = emuToPx(value);
  });
  return anchor;
}
