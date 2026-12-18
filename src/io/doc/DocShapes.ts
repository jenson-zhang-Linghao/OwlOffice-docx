import { DEFAULT_SHAPE_LINE_WIDTH, EMPTY_INSETS, type GraphicShape, type ShapePreset } from "../../model/graphic/Shape";
import type { Drawing } from "../../model/inline/Drawing";
import { emuToPx, pxToEmu } from "../../shared/units";

// OfficeArt MSOSPT identifiers for standalone shapes with built-in geometry.
const presets = new Map<number, ShapePreset>([
  [1, "rect"], [2, "roundRect"], [3, "ellipse"], [4, "diamond"], [5, "triangle"],
  [7, "parallelogram"], [8, "trapezoid"], [9, "hexagon"], [10, "octagon"], [11, "plus"],
  [12, "star5"], [13, "rightArrow"], [20, "line"], [55, "chevron"], [56, "pentagon"],
  [66, "leftArrow"], [67, "downArrow"], [68, "upArrow"],
]);
const ids = new Map([...presets].map(([id, preset]) => [preset, id]));

function rgb(value: number | undefined, fallback: string): string {
  if (value == null || value >>> 24) return fallback;
  return "#" + [0, 8, 16].map(shift => ((value >>> shift) & 255).toString(16).padStart(2, "0")).join("");
}

function color(value: string): number {
  const n = parseInt(value.replace(/^#/, ""), 16);
  return ((n & 255) << 16) | (n & 0xff00) | ((n >>> 16) & 255);
}

export function readShape(type: number, props: Map<number, number>): GraphicShape | undefined {
  const preset = presets.get(type);
  if (!preset) return;
  const shape: GraphicShape = { preset, insets: { ...EMPTY_INSETS } };
  const fill = props.get(0x1bf) ?? 0;
  const stroke = props.get(0x1ff) ?? 0;
  if (preset !== "line" && (!(fill & 0x100000) || (fill & 0x10))) {
    shape.fill = rgb(props.get(0x181), "#ffffff");
  }
  if (!(stroke & 0x80000) || (stroke & 8)) {
    shape.line = rgb(props.get(0x1c0), "#000000");
    shape.lineWidth = emuToPx(props.get(0x1cb) ?? 9525);
  } else shape.lineWidth = 0;
  return shape;
}

export function shapeType(shape: GraphicShape): number {
  const id = ids.get(shape.preset);
  if (!id || shape.text) throw new Error("DOC 无法保留此图片或绘图对象，请另存为 DOCX。");
  return id;
}

export function shapeProperties(shape: GraphicShape) {
  const props = new Map<number, number>();
  if (shape.fill) props.set(0x181, color(shape.fill));
  props.set(0x1bf, shape.fill ? 0x100010 : 0x100000);
  if (shape.line) {
    props.set(0x1c0, color(shape.line));
    props.set(0x1cb, pxToEmu(shape.lineWidth ?? DEFAULT_SHAPE_LINE_WIDTH));
  }
  props.set(0x1ff, shape.line ? 0x80008 : 0x80000);
  return props;
}

export function drawingFlags(drawing: Drawing): number {
  return 0xa00 | (drawing.flipH ? 0x40 : 0) | (drawing.flipV ? 0x80 : 0);
}
